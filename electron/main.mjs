import { app, BrowserWindow, dialog } from 'electron'
import { join } from 'node:path'
import { createPayrollServer } from '../server/index.mjs'

app.setName('Smart Payroll')
app.setAppUserModelId('com.smartpayroll.desktop')

let payrollServer
let mainWindow
let appUrl
let isClosing = false

const hasSingleInstanceLock = app.requestSingleInstanceLock()

if (!hasSingleInstanceLock) {
  app.quit()
} else {
  app.on('second-instance', () => {
    if (!mainWindow) return
    if (mainWindow.isMinimized()) mainWindow.restore()
    mainWindow.focus()
  })

  app.whenReady().then(startDesktopApp).catch((error) => {
    dialog.showErrorBox(
      'تعذر تشغيل Smart Payroll',
      error instanceof Error ? error.message : String(error),
    )
    app.quit()
  })

  app.on('activate', () => {
    if (appUrl && !mainWindow) void createMainWindow()
  })

  app.on('window-all-closed', () => {
    if (process.platform !== 'darwin') app.quit()
  })

  app.on('before-quit', (event) => {
    if (!payrollServer || isClosing) return
    event.preventDefault()
    isClosing = true
    void payrollServer.close().then(() => {
      payrollServer = undefined
      app.quit()
    }).catch((error) => {
      dialog.showErrorBox(
        'تعذر إغلاق قاعدة البيانات بأمان',
        error instanceof Error ? error.message : String(error),
      )
      app.exit(1)
    })
  })
}

async function startDesktopApp() {
  payrollServer = createPayrollServer({
    dataDir: join(app.getPath('appData'), 'Smart Payroll', 'data'),
    port: 0,
  })
  const address = await payrollServer.listen()
  if (!address || typeof address === 'string') {
    throw new Error('تعذر الحصول على عنوان تشغيل التطبيق.')
  }
  appUrl = `http://127.0.0.1:${address.port}`
  await createMainWindow()
}

async function createMainWindow() {
  mainWindow = new BrowserWindow({
    title: 'Smart Payroll',
    width: 1440,
    height: 960,
    minWidth: 1024,
    minHeight: 700,
    show: false,
    autoHideMenuBar: true,
    backgroundColor: '#f6f7fb',
    webPreferences: {
      contextIsolation: true,
      nodeIntegration: false,
      sandbox: true,
    },
  })

  mainWindow.once('ready-to-show', () => mainWindow?.show())
  mainWindow.on('closed', () => {
    mainWindow = undefined
  })
  await mainWindow.loadURL(appUrl)
}
