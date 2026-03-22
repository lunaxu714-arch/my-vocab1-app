const express = require('express')
const cors = require('cors')
const multer = require('multer')
const XLSX = require('xlsx')
const sqlite3 = require('sqlite3').verbose()
const fs = require('fs')
const path = require('path')
const PDFDocument = require('pdfkit')

const app = express()
app.use(cors())
app.use(express.json())

const BASE_DIR = __dirname
const DB_PATH = path.join(BASE_DIR, 'words.db')
const UPLOAD_DIR = path.join(BASE_DIR, 'uploads')

if (!fs.existsSync(UPLOAD_DIR)) {
  fs.mkdirSync(UPLOAD_DIR, { recursive: true })
}

const db = new sqlite3.Database(DB_PATH)

db.serialize(() => {
  db.run(`
    CREATE TABLE IF NOT EXISTS words (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      thai TEXT,
      chinese TEXT,
      audio TEXT,
      status TEXT DEFAULT 'new',
      import_id INTEGER,
      created_at DATETIME DEFAULT CURRENT_TIMESTAMP,
      learned_at DATETIME,
      next_review DATETIME,
      memory_strength INTEGER DEFAULT 0
    )
  `)

  db.run(`
    CREATE TABLE IF NOT EXISTS import_files (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      file_name TEXT,
      book_name TEXT,
      imported_at DATETIME DEFAULT CURRENT_TIMESTAMP
    )
  `)

  db.run(`
    CREATE TABLE IF NOT EXISTS checkins (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      checkin_date TEXT UNIQUE,
      image_index INTEGER DEFAULT 0,
      created_at DATETIME DEFAULT CURRENT_TIMESTAMP
    )
  `)
})

function runAsync(sql, params = []) {
  return new Promise((resolve, reject) => {
    db.run(sql, params, function (err) {
      if (err) reject(err)
      else resolve(this)
    })
  })
}

function getAsync(sql, params = []) {
  return new Promise((resolve, reject) => {
    db.get(sql, params, (err, row) => {
      if (err) reject(err)
      else resolve(row)
    })
  })
}

function allAsync(sql, params = []) {
  return new Promise((resolve, reject) => {
    db.all(sql, params, (err, rows) => {
      if (err) reject(err)
      else resolve(rows)
    })
  })
}

function todayStr() {
  const d = new Date()
  const y = d.getFullYear()
  const m = String(d.getMonth() + 1).padStart(2, '0')
  const day = String(d.getDate()).padStart(2, '0')
  return `${y}-${m}-${day}`
}

function calcUserLevel(totalRemembered) {
  const thresholds = [0, 10, 25, 45, 70, 100, 140, 190, 250, 320]
  let level = 1
  for (let i = 0; i < thresholds.length; i++) {
    if (totalRemembered >= thresholds[i]) level = i + 1
  }
  return Math.min(level, 10)
}

function shuffle(arr) {
  return [...arr].sort(() => Math.random() - 0.5)
}

const storage = multer.diskStorage({
  destination: (req, file, cb) => cb(null, UPLOAD_DIR),
  filename: (req, file, cb) => {
    const ext = path.extname(file.originalname || '') || '.dat'
    cb(null, `${Date.now()}_${Math.random().toString(36).slice(2, 8)}${ext}`)
  }
})
const upload = multer({ storage })

app.use('/uploads', express.static(UPLOAD_DIR))

// 统计：用户等级
app.get('/stats', async (req, res) => {
  try {
    const row = await getAsync(`
      SELECT COUNT(*) AS total
      FROM words
      WHERE status IN ('done', 'remembered')
    `)

    const total = row?.total || 0
    const level = calcUserLevel(total)

    res.send({
      totalRemembered: total,
      userLevel: level
    })
  } catch (error) {
    console.error(error)
    res.status(500).send({ error: error.message })
  }
})

// 导入 Excel
app.post('/import', upload.single('file'), async (req, res) => {
  try {
    if (!req.file) {
      return res.status(400).send({ error: '没有上传文件' })
    }

    const originalName = req.file.originalname || '未命名词汇本'
    const defaultBookName = path.basename(originalName, path.extname(originalName))

    const fileRecord = await runAsync(
      `INSERT INTO import_files (file_name, book_name) VALUES (?, ?)`,
      [originalName, defaultBookName]
    )

    const importId = fileRecord.lastID

    const workbook = XLSX.readFile(req.file.path)
    const sheet = workbook.Sheets[workbook.SheetNames[0]]
    const data = XLSX.utils.sheet_to_json(sheet)

    let count = 0

    for (const row of data) {
      const values = Object.values(row)
      const thai = values[0] ? String(values[0]).trim() : ''
      const chinese = values[1] ? String(values[1]).trim() : ''

      if (thai && chinese) {
        await runAsync(
          `INSERT INTO words (thai, chinese, status, import_id, next_review, memory_strength)
           VALUES (?, ?, 'new', ?, datetime('now'), 0)`,
          [thai, chinese, importId]
        )
        count++
      }
    }

    res.send({
      success: true,
      count,
      importId,
      bookName: defaultBookName
    })
  } catch (error) {
    console.error(error)
    res.status(500).send({ error: error.message })
  }
})

// 词汇本列表
app.get('/imports', async (req, res) => {
  try {
    const rows = await allAsync(`
      SELECT
        i.id,
        i.file_name,
        i.book_name,
        i.imported_at,
        COUNT(w.id) AS word_count
      FROM import_files i
      LEFT JOIN words w ON w.import_id = i.id
      GROUP BY i.id
      ORDER BY i.imported_at DESC
    `)

    res.send(rows)
  } catch (error) {
    console.error(error)
    res.status(500).send({ error: error.message })
  }
})

app.post('/imports/:id/rename', async (req, res) => {
  try {
    const id = req.params.id
    const bookName = String(req.body.bookName || '').trim()

    if (!bookName) {
      return res.status(400).send({ error: '书名不能为空' })
    }

    await runAsync(`UPDATE import_files SET book_name=? WHERE id=?`, [bookName, id])
    res.send({ success: true })
  } catch (error) {
    console.error(error)
    res.status(500).send({ error: error.message })
  }
})

// 每日计划：新词 + 复习，乱序
app.get('/daily-plan', async (req, res) => {
  try {
    const newCount = Number(req.query.newCount || 10)
    const reviewCount = Number(req.query.reviewCount || 20)

    const newWords = await allAsync(
      `SELECT * FROM words
       WHERE status='new'
       ORDER BY RANDOM()
       LIMIT ?`,
      [newCount]
    )

    const reviewWords = await allAsync(
      `SELECT * FROM words
       WHERE status='reviewing'
       ORDER BY RANDOM()
       LIMIT ?`,
      [reviewCount]
    )

    const plan = shuffle([...newWords, ...reviewWords])
    res.send(plan)
  } catch (error) {
    console.error(error)
    res.status(500).send({ error: error.message })
  }
})

// 兼容接口
app.get('/words', async (req, res) => {
  try {
    const rows = await allAsync(
      `SELECT * FROM words
       WHERE status IN ('new', 'reviewing')
       ORDER BY RANDOM()
       LIMIT 20`
    )
    res.send(rows)
  } catch (error) {
    console.error(error)
    res.status(500).send({ error: error.message })
  }
})

// 背词动作
// know -> 进已背完
// remember -> 进已记住
// dont -> 回复习池
app.post('/review', async (req, res) => {
  try {
    const { id, action } = req.body

    if (!id) {
      return res.status(400).send({ error: '缺少单词 id' })
    }

    const word = await getAsync(`SELECT * FROM words WHERE id=?`, [id])
    if (!word) {
      return res.status(404).send({ error: '找不到单词' })
    }

    let nextStrength = word.memory_strength || 0

    if (action === 'know' || action === 'remember') {
      nextStrength = Math.min(nextStrength + 1, 10)
    } else if (action === 'dont') {
      nextStrength = Math.max(nextStrength - 1, 0)
    }

    if (action === 'know') {
      await runAsync(
        `UPDATE words
         SET status='done',
             learned_at=datetime('now'),
             memory_strength=?
         WHERE id=?`,
        [nextStrength, id]
      )
      return res.send({ success: true, status: 'done' })
    }

    if (action === 'remember') {
      await runAsync(
        `UPDATE words
         SET status='remembered',
             learned_at=datetime('now'),
             memory_strength=?
         WHERE id=?`,
        [nextStrength, id]
      )
      return res.send({ success: true, status: 'remembered' })
    }

    if (action === 'dont') {
      await runAsync(
        `UPDATE words
         SET status='reviewing',
             next_review=datetime('now'),
             memory_strength=?
         WHERE id=?`,
        [nextStrength, id]
      )
      return res.send({ success: true, status: 'reviewing' })
    }

    return res.status(400).send({ error: '未知动作' })
  } catch (error) {
    console.error(error)
    res.status(500).send({ error: error.message })
  }
})

// 已背完
app.get('/done-words', async (req, res) => {
  try {
    const rows = await allAsync(`
      SELECT id, thai, chinese, audio, memory_strength, learned_at
      FROM words
      WHERE status='done'
      ORDER BY learned_at DESC
    `)
    res.send(rows)
  } catch (error) {
    console.error(error)
    res.status(500).send({ error: error.message })
  }
})

// 重新复习当前已背完词汇：每次转 20 个到 reviewing
app.post('/done-words/review-again', async (req, res) => {
  try {
    const rows = await allAsync(`
      SELECT id, thai, chinese, audio, memory_strength, learned_at
      FROM words
      WHERE status='done'
      ORDER BY RANDOM()
      LIMIT 20
    `)

    for (const row of rows) {
      await runAsync(
        `UPDATE words
         SET status='reviewing',
             next_review=datetime('now')
         WHERE id=?`,
        [row.id]
      )
    }

    res.send({ success: true, moved: rows.length, rows })
  } catch (error) {
    console.error(error)
    res.status(500).send({ error: error.message })
  }
})

app.get('/export-done', async (req, res) => {
  try {
    const rows = await allAsync(`
      SELECT
        thai AS 泰语,
        chinese AS 中文,
        memory_strength AS 记忆强度,
        CASE WHEN audio IS NOT NULL THEN '有' ELSE '无' END AS 是否有录音,
        learned_at AS 背完时间
      FROM words
      WHERE status='done'
      ORDER BY learned_at DESC
    `)

    const worksheet = XLSX.utils.json_to_sheet(rows)
    const workbook = XLSX.utils.book_new()
    XLSX.utils.book_append_sheet(workbook, worksheet, '已背完词汇')

    const filePath = path.join(UPLOAD_DIR, 'done_words.xlsx')
    XLSX.writeFile(workbook, filePath)

    res.download(filePath, '已背完词汇.xlsx')
  } catch (error) {
    console.error(error)
    res.status(500).send({ error: error.message })
  }
})

// 已记住
app.get('/remembered-words', async (req, res) => {
  try {
    const rows = await allAsync(`
      SELECT id, thai, chinese, audio, memory_strength, learned_at
      FROM words
      WHERE status='remembered'
      ORDER BY learned_at DESC
    `)
    res.send(rows)
  } catch (error) {
    console.error(error)
    res.status(500).send({ error: error.message })
  }
})

app.post('/release-remembered', async (req, res) => {
  try {
    const result = await runAsync(`
      UPDATE words
      SET status='reviewing',
          next_review=datetime('now')
      WHERE status='remembered'
    `)

    res.send({ success: true, changed: result.changes || 0 })
  } catch (error) {
    console.error(error)
    res.status(500).send({ error: error.message })
  }
})

app.get('/export-remembered-excel', async (req, res) => {
  try {
    const rows = await allAsync(`
      SELECT
        thai AS 泰语,
        chinese AS 中文,
        memory_strength AS 记忆强度,
        CASE WHEN audio IS NOT NULL THEN '有' ELSE '无' END AS 是否有录音,
        learned_at AS 记住时间
      FROM words
      WHERE status='remembered'
      ORDER BY learned_at DESC
    `)

    const worksheet = XLSX.utils.json_to_sheet(rows)
    const workbook = XLSX.utils.book_new()
    XLSX.utils.book_append_sheet(workbook, worksheet, '已记住单词')

    const filePath = path.join(UPLOAD_DIR, 'remembered_words.xlsx')
    XLSX.writeFile(workbook, filePath)

    res.download(filePath, '已记住单词.xlsx')
  } catch (error) {
    console.error(error)
    res.status(500).send({ error: error.message })
  }
})

app.get('/export-remembered-pdf', async (req, res) => {
  try {
    const rows = await allAsync(`
      SELECT thai, chinese, memory_strength, audio, learned_at
      FROM words
      WHERE status='remembered'
      ORDER BY learned_at DESC
    `)

    const filePath = path.join(UPLOAD_DIR, 'remembered_words.pdf')
    const doc = new PDFDocument({ margin: 40, size: 'A4' })
    const stream = fs.createWriteStream(filePath)
    doc.pipe(stream)

    doc.fontSize(18).text('Remembered Words', { align: 'center' })
    doc.moveDown()

    rows.forEach((item, index) => {
      doc
        .fontSize(12)
        .text(`${index + 1}. Thai: ${item.thai || ''}`)
        .text(`Chinese: ${item.chinese || ''}`)
        .text(`Memory Strength: ${item.memory_strength || 0}`)
        .text(`Audio: ${item.audio ? 'Yes' : 'No'}`)
        .text(`Time: ${item.learned_at || ''}`)
        .moveDown(0.8)
    })

    doc.end()

    stream.on('finish', () => {
      res.download(filePath, 'remembered_words.pdf')
    })
  } catch (error) {
    console.error(error)
    res.status(500).send({ error: error.message })
  }
})

// 录音上传并绑定到当前词
app.post('/upload-audio', upload.single('file'), async (req, res) => {
  try {
    const id = req.body.id

    if (!req.file) {
      return res.status(400).send({ error: '没有上传录音文件' })
    }
    if (!id) {
      return res.status(400).send({ error: '缺少单词 id' })
    }

    const relativePath = `uploads/${path.basename(req.file.path)}`
    await runAsync(`UPDATE words SET audio=? WHERE id=?`, [relativePath, id])

    res.send({ success: true, audio: relativePath })
  } catch (error) {
    console.error(error)
    res.status(500).send({ error: error.message })
  }
})

// 打卡
app.get('/checkins', async (req, res) => {
  try {
    const rows = await allAsync(`
      SELECT checkin_date, image_index
      FROM checkins
      ORDER BY checkin_date DESC
    `)
    res.send(rows)
  } catch (error) {
    console.error(error)
    res.status(500).send({ error: error.message })
  }
})

app.post('/checkin', async (req, res) => {
  try {
    const { imageIndex = 0 } = req.body
    const date = todayStr()

    await runAsync(
      `INSERT OR REPLACE INTO checkins (checkin_date, image_index)
       VALUES (?, ?)`,
      [date, imageIndex]
    )

    res.send({ success: true, checkinDate: date, imageIndex })
  } catch (error) {
    console.error(error)
    res.status(500).send({ error: error.message })
  }
})

const PORT = process.env.PORT || 3000

app.listen(PORT, () => {
  console.log(`🚀 后端启动成功：http://localhost:${PORT}`)
})