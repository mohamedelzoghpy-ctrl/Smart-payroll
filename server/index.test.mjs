import assert from 'node:assert/strict'
import { pbkdf2Sync, randomBytes } from 'node:crypto'
import { mkdtemp, readdir, rm, utimes, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { DatabaseSync } from 'node:sqlite'
import { afterEach, test } from 'node:test'
import { createPayrollServer } from './index.mjs'

const running = []

afterEach(async () => {
  await Promise.all(running.splice(0).map(async ({ app, dataDir }) => {
    await app.close()
    await rm(dataDir, { recursive: true, force: true })
  }))
})

async function createClient(existingDataDir) {
  const dataDir = existingDataDir || await mkdtemp(join(tmpdir(), 'smart-payroll-test-'))
  const app = createPayrollServer({ dataDir, port: 0, backupIntervalMs: 0 })
  const address = await app.listen()
  const baseUrl = `http://${address.address}:${address.port}`
  let cookie = ''
  running.push({ app, dataDir })

  const request = async (path, options = {}) => {
    const response = await fetch(`${baseUrl}${path}`, {
      ...options,
      headers: {
        ...(options.body ? { 'Content-Type': 'application/json' } : {}),
        ...(cookie ? { Cookie: cookie } : {}),
        ...options.headers,
      },
    })
    const setCookie = response.headers.get('set-cookie')
    if (setCookie) cookie = setCookie.split(';', 1)[0]
    return response
  }

  return { request, dataDir }
}

test('requires authentication, creates an account, stores state, and records changes', async () => {
  const { request } = await createClient()
  const unauthorized = await request('/api/state')
  assert.equal(unauthorized.status, 401)

  const setup = await request('/api/auth/setup', {
    method: 'POST',
    body: JSON.stringify({ username: 'admin', password: 'secure-password-123' }),
  })
  assert.equal(setup.status, 201)

  const state = { smartPayrollEmployees: [{ id: 1, name: 'Test' }] }
  const save = await request('/api/state', { method: 'PUT', body: JSON.stringify({ state }) })
  assert.equal(save.status, 200)

  const loaded = await request('/api/state')
  assert.deepEqual((await loaded.json()).state, state)

  const audit = await request('/api/audit')
  const events = (await audit.json()).events
  assert.ok(events.some((event) => event.category === 'employees'))
  assert.ok(events.some((event) => event.action === 'account_created'))
  assert.ok(events.some((event) => event.action === 'backup_created'))
  const backups = await request('/api/backups')
  assert.equal((await backups.json()).backups.length, 2)
})

test('rejects short passwords and creates a readable backup', async () => {
  const { request } = await createClient()
  const invalidSetup = await request('/api/auth/setup', {
    method: 'POST',
    body: JSON.stringify({ username: 'admin', password: 'short' }),
  })
  assert.equal(invalidSetup.status, 400)

  await request('/api/auth/setup', {
    method: 'POST',
    body: JSON.stringify({ username: 'admin', password: 'secure-password-123' }),
  })
  const backup = await request('/api/backups', { method: 'POST' })
  assert.equal(backup.status, 201)
  const backups = await request('/api/backups')
  assert.equal((await backups.json()).backups.length, 2)
})

test('accepts the configured ten-character minimum for the first admin password', async () => {
  const { request } = await createClient()
  const setup = await request('/api/auth/setup', {
    method: 'POST',
    body: JSON.stringify({ username: 'admin', password: 'x'.repeat(10) }),
  })
  assert.equal(setup.status, 201)
})

test('updates the manager name and changes the password while revoking other sessions', async () => {
  const { request, dataDir } = await createClient()
  await request('/api/auth/setup', {
    method: 'POST',
    body: JSON.stringify({ username: 'admin', password: 'secure-password-123' }),
  })

  const initialAccount = await request('/api/account')
  assert.deepEqual(await initialAccount.json(), { username: 'admin', displayName: 'admin' })

  const updateName = await request('/api/account', {
    method: 'PUT',
    body: JSON.stringify({ displayName: 'مدير الرواتب' }),
  })
  assert.equal(updateName.status, 200)
  assert.equal((await updateName.json()).displayName, 'مدير الرواتب')

  const otherSession = await createClient(dataDir)
  const otherLogin = await otherSession.request('/api/auth/login', {
    method: 'POST',
    body: JSON.stringify({ username: 'admin', password: 'secure-password-123' }),
  })
  assert.equal(otherLogin.status, 200)

  const wrongPassword = await request('/api/auth/change-password', {
    method: 'POST',
    body: JSON.stringify({
      currentPassword: 'wrong-password-123',
      newPassword: 'replacement-password-456',
      confirmPassword: 'replacement-password-456',
    }),
  })
  assert.equal(wrongPassword.status, 400)

  const changePassword = await request('/api/auth/change-password', {
    method: 'POST',
    body: JSON.stringify({
      currentPassword: 'secure-password-123',
      newPassword: 'replacement-password-456',
      confirmPassword: 'replacement-password-456',
    }),
  })
  assert.equal(changePassword.status, 200)
  assert.equal((await request('/api/account')).status, 200)
  assert.equal((await otherSession.request('/api/account')).status, 401)

  const oldLogin = await (await createClient(dataDir)).request('/api/auth/login', {
    method: 'POST',
    body: JSON.stringify({ username: 'admin', password: 'secure-password-123' }),
  })
  assert.equal(oldLogin.status, 401)
  const newLogin = await (await createClient(dataDir)).request('/api/auth/login', {
    method: 'POST',
    body: JSON.stringify({ username: 'admin', password: 'replacement-password-456' }),
  })
  assert.equal(newLogin.status, 200)
})

test('previews and restores payroll data while preserving the account and creating a safety backup', async () => {
  const { request } = await createClient()
  await request('/api/auth/setup', {
    method: 'POST',
    body: JSON.stringify({ username: 'admin', password: 'secure-password-123' }),
  })

  const originalState = {
    smartPayrollEmployees: [{ id: 1, name: 'Before restore' }],
    smartPayrollBranches: ['الفرع الرئيسي'],
    smartPayrollArchives: { '2026-11': { rows: [{ employeeId: 1 }] } },
  }
  await request('/api/state', { method: 'PUT', body: JSON.stringify({ state: originalState }) })
  const backupResponse = await request('/api/backups', { method: 'POST' })
  const backup = await backupResponse.json()

  const newerState = { smartPayrollEmployees: [{ id: 2, name: 'Current data' }] }
  await request('/api/state', { method: 'PUT', body: JSON.stringify({ state: newerState }) })

  const previewResponse = await request(`/api/backups/preview?name=${encodeURIComponent(backup.name)}`)
  assert.equal(previewResponse.status, 200)
  const preview = await previewResponse.json()
  assert.equal(preview.employeeCount, 1)
  assert.equal(preview.branchCount, 1)
  assert.equal(preview.archiveCount, 1)

  const restoreResponse = await request('/api/backups/restore', {
    method: 'POST',
    body: JSON.stringify({ name: backup.name }),
  })
  assert.equal(restoreResponse.status, 200)
  const restored = await restoreResponse.json()
  assert.equal(restored.restored, true)
  assert.ok(restored.safetyBackup)
  assert.deepEqual((await (await request('/api/state')).json()).state, originalState)
  assert.equal((await request('/api/account')).status, 200)
  assert.ok(restored.backups.some((item) => item.name === restored.safetyBackup))

  const audit = await request('/api/audit')
  assert.ok((await audit.json()).events.some((event) => event.action === 'backup_restored'))
  assert.equal((await request('/api/backups/preview?name=..%2F..%2Foutside.sqlite')).status, 404)
})

test('migrates an existing user table without losing its account', async () => {
  const dataDir = await mkdtemp(join(tmpdir(), 'smart-payroll-legacy-test-'))
  const database = new DatabaseSync(join(dataDir, 'smart-payroll.sqlite'))
  database.exec(`
    CREATE TABLE users (
      username TEXT PRIMARY KEY,
      password_salt TEXT NOT NULL,
      password_hash TEXT NOT NULL,
      created_at TEXT NOT NULL
    )
  `)
  const salt = randomBytes(16)
  const password = 'legacy-password-123'
  const passwordHash = pbkdf2Sync(password, salt, 310_000, 32, 'sha256')
  database.prepare('INSERT INTO users VALUES (?, ?, ?, ?)').run(
    'admin',
    salt.toString('base64url'),
    passwordHash.toString('base64url'),
    new Date().toISOString(),
  )
  database.close()

  const { request } = await createClient(dataDir)
  const login = await request('/api/auth/login', {
    method: 'POST',
    body: JSON.stringify({ username: 'admin', password }),
  })
  assert.equal(login.status, 200)
  const account = await request('/api/account')
  assert.deepEqual(await account.json(), { username: 'admin', displayName: 'admin' })
})

test('removes backups older than the seven-day retention window', async () => {
  const dataDir = await mkdtemp(join(tmpdir(), 'smart-payroll-test-'))
  const app = createPayrollServer({ dataDir, port: 0, backupIntervalMs: 0 })
  await app.listen()
  running.push({ app, dataDir })

  const backupDir = join(dataDir, 'backups')
  const staleBackup = join(backupDir, 'smart-payroll-2020-01-01T00-00-00.sqlite')
  await writeFile(staleBackup, 'expired')
  const expiredAt = new Date(Date.now() - 8 * 24 * 60 * 60 * 1000)
  await utimes(staleBackup, expiredAt, expiredAt)

  app.createBackup()
  const backups = (await readdir(backupDir)).filter((name) => name.endsWith('.sqlite'))
  assert.ok(!backups.includes('smart-payroll-2020-01-01T00-00-00.sqlite'))
  assert.ok(backups.length >= 1)
})
