import { createHash, pbkdf2Sync, randomBytes, timingSafeEqual } from 'node:crypto'
import { DatabaseSync } from 'node:sqlite'
import { chmodSync, createReadStream, copyFileSync, existsSync, mkdirSync, readdirSync, statSync, unlinkSync } from 'node:fs'
import { createServer } from 'node:http'
import { extname, join, resolve, sep } from 'node:path'
import { fileURLToPath } from 'node:url'

const projectRoot = resolve(fileURLToPath(new URL('../', import.meta.url)))
const cookieName = 'smart_payroll_session'
const sessionLifetimeMs = 12 * 60 * 60 * 1000
const backupRetentionMs = 7 * 24 * 60 * 60 * 1000
const maxRequestBytes = 10 * 1024 * 1024

const stateKeyMetadata = {
  smartPayrollEmployees: { category: 'employees', label: 'بيانات الموظفين' },
  smartPayrollBranches: { category: 'settings', label: 'الفروع' },
  smartPayrollCompanyName: { category: 'settings', label: 'اسم الشركة' },
  smartPayrollWorkHoursPerDay: { category: 'settings', label: 'ساعات العمل يوميًا' },
  smartPayrollWorkDaysPerMonth: { category: 'settings', label: 'أيام العمل شهريًا' },
  smartPayrollAttendance: { category: 'attendance', label: 'سجلات الحضور' },
  smartPayrollAdjustments: { category: 'adjustments', label: 'الإضافي والخصومات' },
  smartPayrollAdvances: { category: 'advances', label: 'السلف' },
  smartPayrollArchives: { category: 'payroll', label: 'أرشيف المرتبات' },
  smartPayrollEmployeeStatuses: { category: 'payments', label: 'حالات صرف المرتبات' },
  smartPayrollCarriedBalances: { category: 'payments', label: 'الأرصدة المرحلة' },
}

const auditActions = {
  initial_data_saved: 'بدء حفظ بيانات النظام',
  data_changed: 'تعديل بيانات',
  account_created: 'إنشاء حساب المدير',
  login: 'تسجيل دخول',
  logout: 'تسجيل خروج',
  backup_created: 'إنشاء نسخة احتياطية',
  backup_restored: 'استعادة نسخة احتياطية',
  manager_name_changed: 'تعديل اسم المدير',
  password_changed: 'تغيير كلمة المرور',
}

function hashToken(token) {
  return createHash('sha256').update(token).digest('hex')
}

function parseCookies(header = '') {
  return Object.fromEntries(header.split(';').map((part) => {
    const separator = part.indexOf('=')
    if (separator < 0) return ['', '']
    return [part.slice(0, separator).trim(), decodeURIComponent(part.slice(separator + 1).trim())]
  }).filter(([key]) => key))
}

function readJson(request) {
  return new Promise((resolveBody, rejectBody) => {
    let body = ''
    request.setEncoding('utf8')
    request.on('data', (chunk) => {
      body += chunk
      if (Buffer.byteLength(body) > maxRequestBytes) {
        rejectBody(Object.assign(new Error('الطلب أكبر من الحجم المسموح.'), { status: 413 }))
        request.destroy()
      }
    })
    request.on('end', () => {
      try {
        resolveBody(body ? JSON.parse(body) : {})
      } catch {
        rejectBody(Object.assign(new Error('صيغة البيانات غير صحيحة.'), { status: 400 }))
      }
    })
    request.on('error', rejectBody)
  })
}

function sendJson(response, status, data, extraHeaders = {}) {
  response.writeHead(status, {
    'Content-Type': 'application/json; charset=utf-8',
    'Cache-Control': 'no-store',
    'X-Content-Type-Options': 'nosniff',
    ...extraHeaders,
  })
  response.end(JSON.stringify(data))
}

function summarizeStateValue(key, value) {
  if (value === undefined) return null
  if (key === 'smartPayrollEmployees' && Array.isArray(value)) {
    return value.slice(0, 100).map(({ id, code, name, department, branch, salary, status, archivedAt }) => ({
      id, code, name, department, branch, salary, status, archivedAt,
    }))
  }
  if (key === 'smartPayrollArchives' && value && typeof value === 'object' && !Array.isArray(value)) {
    return Object.entries(value).slice(0, 100).map(([periodKey, archive]) => ({
      periodKey,
      startDate: archive?.startDate,
      endDate: archive?.endDate,
      branch: archive?.branch,
      closedAt: archive?.closedAt,
      totalNet: archive?.totalNet,
      employeeCount: Array.isArray(archive?.rows) ? archive.rows.length : 0,
    }))
  }
  if (key === 'smartPayrollEmployeeStatuses' && Array.isArray(value)) {
    return value.slice(0, 100).map(({ employeeId, periodKey, status, paidAmount, paidDate, reason }) => ({
      employeeId, periodKey, status, paidAmount, paidDate, reason,
    }))
  }
  if (key === 'smartPayrollAdjustments' && Array.isArray(value)) {
    return value.slice(0, 100).map(({ id, employeeId, type, date, amount }) => ({
      id, employeeId, type, date, amount,
    }))
  }
  if (key === 'smartPayrollAdvances' && Array.isArray(value)) {
    return value.slice(0, 100).map(({ id, employeeId, amount, date, deductionType }) => ({
      id, employeeId, amount, date, deductionType,
    }))
  }
  if (key === 'smartPayrollCarriedBalances' && Array.isArray(value)) {
    return value.slice(0, 100).map(({ employeeId, periodKey, amount, reason }) => ({
      employeeId, periodKey, amount, reason,
    }))
  }
  if (key === 'smartPayrollAttendance' && value && typeof value === 'object' && !Array.isArray(value)) {
    const entries = Object.entries(value)
    return {
      count: entries.length,
      presentCount: entries.filter(([, present]) => present === true).length,
      entries: entries.slice(0, 100).map(([record, present]) => ({ record, present })),
    }
  }
  if (key === 'smartPayrollBranches' && Array.isArray(value)) return value.slice(0, 100)
  if (Array.isArray(value)) return { count: value.length }
  if (value && typeof value === 'object') {
    return { count: Object.keys(value).length, keys: Object.keys(value).slice(0, 100) }
  }
  return value
}

function createPayrollServer({
  dataDir = process.env.SMART_PAYROLL_DATA_DIR || join(projectRoot, 'data'),
  host = '127.0.0.1',
  port = Number(process.env.SMART_PAYROLL_PORT || 8787),
  backupIntervalMs = 60 * 60 * 1000,
  now = () => new Date(),
} = {}) {
  mkdirSync(dataDir, { recursive: true, mode: 0o700 })
  const resolvedDataDir = resolve(dataDir)
  chmodSync(resolvedDataDir, 0o700)
  const backupDir = join(resolvedDataDir, 'backups')
  mkdirSync(backupDir, { recursive: true, mode: 0o700 })
  chmodSync(backupDir, 0o700)
  const databasePath = join(resolvedDataDir, 'smart-payroll.sqlite')
  const database = new DatabaseSync(databasePath)
  chmodSync(databasePath, 0o600)
  database.exec(`
    PRAGMA journal_mode = DELETE;
    PRAGMA foreign_keys = ON;
    CREATE TABLE IF NOT EXISTS users (
      username TEXT PRIMARY KEY,
      password_salt TEXT NOT NULL,
      password_hash TEXT NOT NULL,
      created_at TEXT NOT NULL
    );
    CREATE TABLE IF NOT EXISTS sessions (
      token_hash TEXT PRIMARY KEY,
      username TEXT NOT NULL REFERENCES users(username) ON DELETE CASCADE,
      expires_at INTEGER NOT NULL
    );
    CREATE TABLE IF NOT EXISTS app_state (
      id INTEGER PRIMARY KEY CHECK (id = 1),
      state_json TEXT NOT NULL,
      updated_at TEXT NOT NULL
    );
    CREATE TABLE IF NOT EXISTS app_metadata (
      key TEXT PRIMARY KEY,
      value TEXT NOT NULL
    );
    CREATE TABLE IF NOT EXISTS audit_events (
      id INTEGER PRIMARY KEY AUTOINCREMENT,
      occurred_at TEXT NOT NULL,
      actor TEXT NOT NULL,
      action TEXT NOT NULL,
      category TEXT NOT NULL,
      summary TEXT NOT NULL,
      before_json TEXT,
      after_json TEXT
    );
  `)
  const userColumns = database.prepare('PRAGMA table_info(users)').all()
  if (!userColumns.some((column) => column.name === 'display_name')) {
    database.exec("ALTER TABLE users ADD COLUMN display_name TEXT NOT NULL DEFAULT ''")
  }

  const recordAudit = (actor, action, category, summary, beforeValue = null, afterValue = null) => {
    database.prepare(`
      INSERT INTO audit_events (occurred_at, actor, action, category, summary, before_json, after_json)
      VALUES (?, ?, ?, ?, ?, ?, ?)
    `).run(
      now().toISOString(),
      actor,
      action,
      category,
      summary,
      beforeValue === null ? null : JSON.stringify(beforeValue),
      afterValue === null ? null : JSON.stringify(afterValue),
    )
  }

  const listBackups = () => readdirSync(backupDir)
    .filter((name) => /^smart-payroll-\d{4}-\d{2}-\d{2}T\d{2}-\d{2}-\d{2}(?:-\d+)?\.sqlite$/.test(name))
    .map((name) => {
      const path = join(backupDir, name)
      const stats = statSync(path)
      return { name, createdAt: stats.mtime.toISOString(), size: stats.size }
    })
    .sort((left, right) => right.createdAt.localeCompare(left.createdAt))

  const createBackup = () => {
    const cutoff = now().getTime() - backupRetentionMs
    for (const backup of listBackups()) {
      if (new Date(backup.createdAt).getTime() < cutoff) unlinkSync(join(backupDir, backup.name))
    }
    const stamp = now().toISOString().replaceAll(':', '-').replace(/\.\d{3}Z$/, '')
    let filename = `smart-payroll-${stamp}.sqlite`
    let suffix = 1
    while (existsSync(join(backupDir, filename))) {
      filename = `smart-payroll-${stamp}-${suffix}.sqlite`
      suffix += 1
    }
    copyFileSync(databasePath, join(backupDir, filename))
    chmodSync(join(backupDir, filename), 0o600)
    return filename
  }

  const readBackupSnapshot = (name) => {
    const backup = listBackups().find((item) => item.name === name)
    if (!backup) {
      throw Object.assign(new Error('النسخة الاحتياطية غير موجودة.'), { status: 404 })
    }
    let snapshot
    try {
      snapshot = new DatabaseSync(join(backupDir, backup.name), { readOnly: true })
      const integrity = snapshot.prepare('PRAGMA integrity_check').get()
      if (Object.values(integrity || {})[0] !== 'ok') {
        throw Object.assign(new Error('النسخة الاحتياطية تالفة ولا يمكن استعادتها.'), { status: 400 })
      }
      const hasStateTable = snapshot.prepare(
        "SELECT 1 FROM sqlite_master WHERE type = 'table' AND name = 'app_state'",
      ).get()
      if (!hasStateTable) {
        throw Object.assign(new Error('النسخة لا تحتوي بيانات رواتب قابلة للاستعادة.'), { status: 400 })
      }
      const stateRow = snapshot.prepare('SELECT state_json, updated_at AS updatedAt FROM app_state WHERE id = 1').get()
      if (!stateRow) {
        throw Object.assign(new Error('النسخة لا تحتوي بيانات رواتب قابلة للاستعادة.'), { status: 400 })
      }
      let state
      try {
        state = JSON.parse(stateRow.state_json)
      } catch {
        throw Object.assign(new Error('بيانات النسخة الاحتياطية غير صالحة.'), { status: 400 })
      }
      if (!state || typeof state !== 'object' || Array.isArray(state)) {
        throw Object.assign(new Error('بيانات النسخة الاحتياطية غير صالحة.'), { status: 400 })
      }
      return {
        backup,
        stateJson: stateRow.state_json,
        updatedAt: stateRow.updatedAt,
        employeeCount: Array.isArray(state.smartPayrollEmployees) ? state.smartPayrollEmployees.length : 0,
        branchCount: Array.isArray(state.smartPayrollBranches) ? state.smartPayrollBranches.length : 0,
        archiveCount: state.smartPayrollArchives && typeof state.smartPayrollArchives === 'object' &&
          !Array.isArray(state.smartPayrollArchives) ? Object.keys(state.smartPayrollArchives).length : 0,
      }
    } catch (error) {
      if (error.status) throw error
      throw Object.assign(new Error('تعذر قراءة النسخة الاحتياطية أو التحقق من سلامتها.'), { status: 400 })
    } finally {
      snapshot?.close()
    }
  }

  const hasBusinessData = (state) => Object.entries(state).some(([key, value]) => {
    if (key === 'smartPayrollCompanyName' || key === 'smartPayrollWorkHoursPerDay' || key === 'smartPayrollWorkDaysPerMonth') {
      return false
    }
    return Array.isArray(value) ? value.length > 0 : Boolean(value && typeof value === 'object' && Object.keys(value).length > 0)
  })

  const hasDataBackup = () =>
    database.prepare('SELECT 1 FROM app_metadata WHERE key = ?').get('has_data_backup') !== undefined

  const markDataBackup = () => {
    database.prepare('INSERT OR REPLACE INTO app_metadata (key, value) VALUES (?, ?)')
      .run('has_data_backup', now().toISOString())
  }

  if (listBackups().length === 0 || Date.now() - new Date(listBackups()[0].createdAt).getTime() >= 24 * 60 * 60 * 1000) {
    createBackup()
  }

  const getSession = (request) => {
    const token = parseCookies(request.headers.cookie)[cookieName]
    if (!token) return null
    const session = database.prepare(`
      SELECT sessions.username AS username, users.username AS user
      FROM sessions JOIN users ON users.username = sessions.username
      WHERE sessions.token_hash = ? AND sessions.expires_at > ?
    `).get(hashToken(token), now().getTime())
    return session ? { username: session.user, tokenHash: hashToken(token) } : null
  }

  const requireSession = (request, response) => {
    const session = getSession(request)
    if (!session) {
      sendJson(response, 401, { error: 'انتهت الجلسة. سجل الدخول مرة أخرى.' })
      return null
    }
    return session
  }

  const isSameOrigin = (request) => {
    const origin = request.headers.origin
    if (!origin) return true
    try {
      const originHost = new URL(origin).hostname
      const requestHost = new URL(`http://${request.headers.host}`).hostname
      return originHost === requestHost && ['127.0.0.1', 'localhost', '[::1]'].includes(originHost)
    } catch {
      return false
    }
  }

  const serveStatic = (request, response) => {
    const distDir = resolve(projectRoot, 'dist')
    if (!existsSync(distDir)) {
      sendJson(response, 503, { error: 'واجهة التطبيق غير مبنية. نفّذ npm run build أولًا.' })
      return
    }
    let pathname
    try {
      pathname = decodeURIComponent(new URL(request.url, 'http://localhost').pathname)
    } catch {
      sendJson(response, 400, { error: 'عنوان الطلب غير صالح.' })
      return
    }
    const requestedPath = pathname === '/' ? 'index.html' : pathname.slice(1)
    const filePath = resolve(distDir, requestedPath)
    if (filePath !== distDir && !filePath.startsWith(`${distDir}${sep}`)) {
      sendJson(response, 404, { error: 'الملف غير موجود.' })
      return
    }
    const resolvedPath = existsSync(filePath) ? filePath : join(distDir, 'index.html')
    const contentTypes = {
      '.css': 'text/css; charset=utf-8',
      '.html': 'text/html; charset=utf-8',
      '.ico': 'image/x-icon',
      '.js': 'text/javascript; charset=utf-8',
      '.json': 'application/json; charset=utf-8',
      '.svg': 'image/svg+xml',
      '.woff2': 'font/woff2',
    }
    response.writeHead(200, {
      'Content-Type': contentTypes[extname(resolvedPath)] || 'application/octet-stream',
      'X-Content-Type-Options': 'nosniff',
    })
    createReadStream(resolvedPath).pipe(response)
  }

  const server = createServer(async (request, response) => {
    const requestUrl = new URL(request.url, `http://${request.headers.host || 'localhost'}`)
    const route = `${request.method} ${requestUrl.pathname}`
    try {
      if (requestUrl.pathname.startsWith('/api/') && !isSameOrigin(request)) {
        sendJson(response, 403, { error: 'الطلب من مصدر غير مسموح.' })
        return
      }
      if (route === 'GET /api/auth/status') {
        const session = getSession(request)
        const user = database.prepare('SELECT username FROM users LIMIT 1').get()
        const sessionUser = session
          ? database.prepare('SELECT username, display_name AS displayName FROM users WHERE username = ?').get(session.username)
          : null
        sendJson(response, 200, {
          setupRequired: !user,
          authenticated: Boolean(session),
          username: session?.username || null,
          displayName: sessionUser?.displayName || sessionUser?.username || null,
        })
        return
      }
      if (route === 'POST /api/auth/setup') {
        const body = await readJson(request)
        const username = String(body.username || '').trim()
        const password = String(body.password || '')
        if (!/^[\p{L}\p{N}_.-]{3,40}$/u.test(username)) {
          sendJson(response, 400, { error: 'اسم المستخدم يجب أن يتكون من 3 إلى 40 حرفًا أو رقمًا.' })
          return
        }
        if (password.length < 10 || password.length > 128) {
          sendJson(response, 400, { error: 'كلمة المرور يجب أن تتكون من 10 إلى 128 حرفًا.' })
          return
        }
        const salt = randomBytes(16)
        const passwordHash = pbkdf2Sync(password, salt, 310_000, 32, 'sha256')
        database.exec('BEGIN IMMEDIATE')
        try {
          if (database.prepare('SELECT 1 FROM users LIMIT 1').get()) {
            database.exec('ROLLBACK')
            sendJson(response, 409, { error: 'تم إعداد حساب المدير مسبقًا.' })
            return
          }
          const createdAt = now().toISOString()
          database.prepare(`
            INSERT INTO users (username, display_name, password_salt, password_hash, created_at)
            VALUES (?, ?, ?, ?, ?)
          `).run(username, username, salt.toString('base64url'), passwordHash.toString('base64url'), createdAt)
          recordAudit(username, 'account_created', 'security', 'تم إنشاء حساب المدير.')
          database.exec('COMMIT')
        } catch (error) {
          database.exec('ROLLBACK')
          throw error
        }
        const token = randomBytes(32).toString('base64url')
        database.prepare('INSERT INTO sessions (token_hash, username, expires_at) VALUES (?, ?, ?)')
          .run(hashToken(token), username, now().getTime() + sessionLifetimeMs)
        sendJson(response, 201, { authenticated: true, username, displayName: username }, {
          'Set-Cookie': `${cookieName}=${encodeURIComponent(token)}; HttpOnly; SameSite=Strict; Path=/; Max-Age=${sessionLifetimeMs / 1000}`,
        })
        return
      }
      if (route === 'POST /api/auth/login') {
        const body = await readJson(request)
        const username = String(body.username || '').trim()
        const password = String(body.password || '')
        const user = database.prepare('SELECT username, display_name AS displayName, password_salt, password_hash FROM users WHERE username = ?')
          .get(username)
        const candidate = user
          ? pbkdf2Sync(password, Buffer.from(user.password_salt, 'base64url'), 310_000, 32, 'sha256')
          : Buffer.alloc(32)
        const expected = user ? Buffer.from(user.password_hash, 'base64url') : Buffer.alloc(32)
        if (!user || !timingSafeEqual(candidate, expected)) {
          sendJson(response, 401, { error: 'اسم المستخدم أو كلمة المرور غير صحيحة.' })
          return
        }
        const token = randomBytes(32).toString('base64url')
        database.prepare('INSERT INTO sessions (token_hash, username, expires_at) VALUES (?, ?, ?)')
          .run(hashToken(token), username, now().getTime() + sessionLifetimeMs)
        recordAudit(username, 'login', 'security', 'تم تسجيل الدخول بنجاح.')
        sendJson(response, 200, { authenticated: true, username, displayName: user.displayName || username }, {
          'Set-Cookie': `${cookieName}=${encodeURIComponent(token)}; HttpOnly; SameSite=Strict; Path=/; Max-Age=${sessionLifetimeMs / 1000}`,
        })
        return
      }
      if (route === 'GET /api/account') {
        const session = requireSession(request, response)
        if (!session) return
        const user = database.prepare('SELECT username, display_name AS displayName FROM users WHERE username = ?')
          .get(session.username)
        sendJson(response, 200, {
          username: user.username,
          displayName: user.displayName || user.username,
        })
        return
      }
      if (route === 'PUT /api/account') {
        const session = requireSession(request, response)
        if (!session) return
        const body = await readJson(request)
        const displayName = String(body.displayName || '').trim()
        if (displayName.length < 2 || displayName.length > 60) {
          sendJson(response, 400, { error: 'اسم مدير النظام يجب أن يكون من حرفين إلى 60 حرفًا.' })
          return
        }
        const current = database.prepare('SELECT display_name AS displayName FROM users WHERE username = ?')
          .get(session.username)
        database.prepare('UPDATE users SET display_name = ? WHERE username = ?').run(displayName, session.username)
        recordAudit(
          session.username,
          'manager_name_changed',
          'security',
          'تم تعديل اسم مدير النظام.',
          { displayName: current.displayName || session.username },
          { displayName },
        )
        sendJson(response, 200, { username: session.username, displayName })
        return
      }
      if (route === 'POST /api/auth/change-password') {
        const session = requireSession(request, response)
        if (!session) return
        const body = await readJson(request)
        const currentPassword = String(body.currentPassword || '')
        const newPassword = String(body.newPassword || '')
        const confirmPassword = String(body.confirmPassword || '')
        const user = database.prepare('SELECT password_salt, password_hash FROM users WHERE username = ?')
          .get(session.username)
        const currentHash = pbkdf2Sync(
          currentPassword,
          Buffer.from(user.password_salt, 'base64url'),
          310_000,
          32,
          'sha256',
        )
        const storedHash = Buffer.from(user.password_hash, 'base64url')
        if (!timingSafeEqual(currentHash, storedHash)) {
          sendJson(response, 400, { error: 'كلمة المرور الحالية غير صحيحة.' })
          return
        }
        if (newPassword.length < 10 || newPassword.length > 128) {
          sendJson(response, 400, { error: 'كلمة المرور الجديدة يجب أن تتكون من 10 إلى 128 حرفًا.' })
          return
        }
        if (newPassword !== confirmPassword) {
          sendJson(response, 400, { error: 'تأكيد كلمة المرور الجديدة غير مطابق.' })
          return
        }
        if (newPassword === currentPassword) {
          sendJson(response, 400, { error: 'اختر كلمة مرور جديدة مختلفة عن الحالية.' })
          return
        }
        const salt = randomBytes(16)
        const passwordHash = pbkdf2Sync(newPassword, salt, 310_000, 32, 'sha256')
        const newToken = randomBytes(32).toString('base64url')
        database.exec('BEGIN IMMEDIATE')
        try {
          database.prepare('UPDATE users SET password_salt = ?, password_hash = ? WHERE username = ?')
            .run(salt.toString('base64url'), passwordHash.toString('base64url'), session.username)
          database.prepare('DELETE FROM sessions WHERE username = ?').run(session.username)
          database.prepare('INSERT INTO sessions (token_hash, username, expires_at) VALUES (?, ?, ?)')
            .run(hashToken(newToken), session.username, now().getTime() + sessionLifetimeMs)
          recordAudit(session.username, 'password_changed', 'security', 'تم تغيير كلمة مرور مدير النظام.')
          database.exec('COMMIT')
        } catch (error) {
          database.exec('ROLLBACK')
          throw error
        }
        sendJson(response, 200, { changed: true }, {
          'Set-Cookie': `${cookieName}=${encodeURIComponent(newToken)}; HttpOnly; SameSite=Strict; Path=/; Max-Age=${sessionLifetimeMs / 1000}`,
        })
        return
      }
      if (route === 'POST /api/auth/logout') {
        const session = getSession(request)
        if (session) {
          database.prepare('DELETE FROM sessions WHERE token_hash = ?').run(session.tokenHash)
          recordAudit(session.username, 'logout', 'security', 'تم تسجيل الخروج.')
        }
        sendJson(response, 200, { authenticated: false }, {
          'Set-Cookie': `${cookieName}=; HttpOnly; SameSite=Strict; Path=/; Max-Age=0`,
        })
        return
      }
      if (route === 'GET /api/state') {
        if (!requireSession(request, response)) return
        const row = database.prepare('SELECT state_json, updated_at FROM app_state WHERE id = 1').get()
        sendJson(response, 200, row
          ? { state: JSON.parse(row.state_json), updatedAt: row.updated_at }
          : { state: null, updatedAt: null })
        return
      }
      if (route === 'PUT /api/state') {
        const session = requireSession(request, response)
        if (!session) return
        const body = await readJson(request)
        if (!body.state || typeof body.state !== 'object' || Array.isArray(body.state)) {
          sendJson(response, 400, { error: 'بيانات الحفظ غير صالحة.' })
          return
        }
        const unknownKeys = Object.keys(body.state).filter((key) => !stateKeyMetadata[key])
        if (unknownKeys.length > 0) {
          sendJson(response, 400, { error: `مفاتيح حفظ غير معروفة: ${unknownKeys.join(', ')}` })
          return
        }
        const nextState = JSON.stringify(body.state)
        const timestamp = now().toISOString()
        const shouldCreateDataBackup = !hasDataBackup() && hasBusinessData(body.state)
        database.exec('BEGIN IMMEDIATE')
        try {
          const previousRow = database.prepare('SELECT state_json FROM app_state WHERE id = 1').get()
          const previousState = previousRow ? JSON.parse(previousRow.state_json) : {}
          const changedKeys = Object.keys(stateKeyMetadata).filter(
            (key) => JSON.stringify(previousState[key]) !== JSON.stringify(body.state[key]),
          )
          database.prepare(`
            INSERT INTO app_state (id, state_json, updated_at) VALUES (1, ?, ?)
            ON CONFLICT(id) DO UPDATE SET state_json = excluded.state_json, updated_at = excluded.updated_at
          `).run(nextState, timestamp)
          for (const key of changedKeys) {
            const metadata = stateKeyMetadata[key]
            const firstSave = !previousRow
            recordAudit(
              session.username,
              firstSave ? 'initial_data_saved' : 'data_changed',
              metadata.category,
              `${firstSave ? 'حُفظت بيانات أولية: ' : 'تغيّرت البيانات: '}${metadata.label}.`,
              summarizeStateValue(key, previousState[key]),
              summarizeStateValue(key, body.state[key]),
            )
          }
          database.exec('COMMIT')
        } catch (error) {
          database.exec('ROLLBACK')
          throw error
        }
        if (shouldCreateDataBackup) {
          const backupName = createBackup()
          recordAudit(
            session.username,
            'backup_created',
            'backups',
            `تم إنشاء النسخة الاحتياطية الأولى للبيانات: ${backupName}.`,
          )
          markDataBackup()
        }
        sendJson(response, 200, { saved: true, updatedAt: timestamp })
        return
      }
      if (route === 'GET /api/audit') {
        if (!requireSession(request, response)) return
        const limit = Math.min(Math.max(Number(requestUrl.searchParams.get('limit')) || 100, 1), 500)
        const events = database.prepare(`
          SELECT id, occurred_at AS occurredAt, actor, action, category, summary,
            before_json AS beforeValue, after_json AS afterValue
          FROM audit_events ORDER BY id DESC LIMIT ?
        `).all(limit).map((event) => ({
          ...event,
          actionLabel: auditActions[event.action] || event.action,
          beforeValue: event.beforeValue ? JSON.parse(event.beforeValue) : null,
          afterValue: event.afterValue ? JSON.parse(event.afterValue) : null,
        }))
        sendJson(response, 200, { events })
        return
      }
      if (route === 'GET /api/backups') {
        if (!requireSession(request, response)) return
        sendJson(response, 200, { backups: listBackups(), retentionDays: 7 })
        return
      }
      if (route === 'GET /api/backups/preview') {
        if (!requireSession(request, response)) return
        const { backup, updatedAt, employeeCount, branchCount, archiveCount } =
          readBackupSnapshot(requestUrl.searchParams.get('name') || '')
        sendJson(response, 200, { ...backup, updatedAt, employeeCount, branchCount, archiveCount })
        return
      }
      if (route === 'POST /api/backups') {
        const session = requireSession(request, response)
        if (!session) return
        const name = createBackup()
        recordAudit(session.username, 'backup_created', 'backups', 'تم إنشاء نسخة احتياطية يدوية.')
        const stateRow = database.prepare('SELECT state_json FROM app_state WHERE id = 1').get()
        if (stateRow && !hasDataBackup() && hasBusinessData(JSON.parse(stateRow.state_json))) markDataBackup()
        sendJson(response, 201, { name, backups: listBackups(), retentionDays: 7 })
        return
      }
      if (route === 'POST /api/backups/restore') {
        const session = requireSession(request, response)
        if (!session) return
        const body = await readJson(request)
        const backupName = String(body.name || '')
        const { stateJson } = readBackupSnapshot(backupName)
        const safetyBackupName = createBackup()
        const timestamp = now().toISOString()
        database.exec('BEGIN IMMEDIATE')
        try {
          const currentRow = database.prepare('SELECT state_json FROM app_state WHERE id = 1').get()
          database.prepare(`
            INSERT INTO app_state (id, state_json, updated_at) VALUES (1, ?, ?)
            ON CONFLICT(id) DO UPDATE SET state_json = excluded.state_json, updated_at = excluded.updated_at
          `).run(stateJson, timestamp)
          recordAudit(
            session.username,
            'backup_restored',
            'backups',
            `تمت استعادة بيانات الرواتب من النسخة ${backupName}، وإنشاء نسخة أمان ${safetyBackupName}.`,
            currentRow ? summarizeStateValue('smartPayrollEmployees', JSON.parse(currentRow.state_json).smartPayrollEmployees) : null,
            summarizeStateValue('smartPayrollEmployees', JSON.parse(stateJson).smartPayrollEmployees),
          )
          database.exec('COMMIT')
        } catch (error) {
          database.exec('ROLLBACK')
          throw error
        }
        sendJson(response, 200, {
          restored: true,
          restoredBackup: backupName,
          safetyBackup: safetyBackupName,
          updatedAt: timestamp,
          backups: listBackups(),
        })
        return
      }
      if (requestUrl.pathname.startsWith('/api/')) {
        sendJson(response, 404, { error: 'مسار API غير موجود.' })
        return
      }
      if (request.method !== 'GET' && request.method !== 'HEAD') {
        sendJson(response, 405, { error: 'الطريقة غير مدعومة.' })
        return
      }
      serveStatic(request, response)
    } catch (error) {
      if (!response.headersSent) {
        if (!error.status) console.error('تعذر معالجة طلب التطبيق:', error)
        sendJson(response, error.status || 500, {
          error: error.status ? error.message : 'حدث خطأ داخلي أثناء معالجة الطلب.',
        })
      } else {
        response.destroy(error)
      }
    }
  })

  const backupTimer = backupIntervalMs > 0
    ? setInterval(() => {
        const backups = listBackups()
        if (backups.length === 0 || Date.now() - new Date(backups[0].createdAt).getTime() >= 24 * 60 * 60 * 1000) {
          try {
            createBackup()
          } catch (error) {
            console.error('تعذر إنشاء النسخة الاحتياطية اليومية:', error)
          }
        }
      }, backupIntervalMs)
    : null
  backupTimer?.unref()

  return {
    server,
    database,
    createBackup,
    async listen() {
      await new Promise((resolveListen, rejectListen) => {
        server.once('error', rejectListen)
        server.listen(port, host, resolveListen)
      })
      return server.address()
    },
    async close() {
      if (backupTimer) clearInterval(backupTimer)
      if (server.listening) {
        await new Promise((resolveClose, rejectClose) => {
          server.close((error) => error ? rejectClose(error) : resolveClose())
        })
      }
      database.close()
    },
  }
}

export { createPayrollServer }

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  let app = createPayrollServer()
  let address
  try {
    address = await app.listen()
  } catch (error) {
    const portInUse = error instanceof Error && 'code' in error && error.code === 'EADDRINUSE'
    if (!portInUse || process.env.SMART_PAYROLL_PORT) {
      await app.close()
      throw error
    }
    await app.close()
    app = createPayrollServer({ port: 0 })
    address = await app.listen()
  }
  console.log(`Smart Payroll listening on http://${address.address}:${address.port}`)
  const shutdown = async () => {
    await app.close()
    process.exit(0)
  }
  process.once('SIGINT', shutdown)
  process.once('SIGTERM', shutdown)
}
