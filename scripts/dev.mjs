import { createServer as createViteServer } from 'vite'
import { createPayrollServer } from '../server/index.mjs'

const api = createPayrollServer({ port: Number(process.env.SMART_PAYROLL_PORT || 0) })
let vite

try {
  const apiAddress = await api.listen()
  process.env.SMART_PAYROLL_PORT = String(apiAddress.port)
  vite = await createViteServer()
  await vite.listen()
  vite.printUrls()
  console.log(`Payroll API listening on http://${apiAddress.address}:${apiAddress.port}`)
} catch (error) {
  await vite?.close()
  await api.close()
  throw error
}

const shutdown = async () => {
  await Promise.all([vite?.close(), api.close()])
  process.exit(0)
}

process.once('SIGINT', shutdown)
process.once('SIGTERM', shutdown)
