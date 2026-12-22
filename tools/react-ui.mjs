import { spawn } from 'node:child_process'
import { once } from 'node:events'
import { resolve } from 'node:path'
import { createServer } from 'vite'

const root = resolve(import.meta.dirname, '..')
const servers = []
try {
  for (const [workspace, port] of [['rword', 5194], ['rplayground', 5195], ['rexcel', 5196], ['tests/lib', 5198]]) {
    const server = await createServer({
      root: resolve(root, workspace),
      server: { host: '127.0.0.1', port, strictPort: true, watch: null },
      logLevel: 'error',
    })
    servers.push(server)
    await server.listen()
  }
  const files = ['history', 'ledger', 'lectern', 'host'].map(name => `tests/react-${name}.browser.mjs`)
  const child = spawn(process.execPath, ['--test', ...files], { cwd: root, stdio: 'inherit' })
  const [code] = await once(child, 'exit')
  process.exitCode = code ?? 1
} finally {
  await Promise.all(servers.map(server => server.close()))
}
