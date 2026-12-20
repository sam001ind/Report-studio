import fs from 'node:fs'
import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'

const PID_FILE = '/tmp/opsgrid-workbench.pid'
const LOOPBACK_ADDRS = new Set(['127.0.0.1', '::1', '::ffff:127.0.0.1'])
const LOOPBACK_HOSTS = new Set(['localhost', '127.0.0.1'])

function isLoopback(req) {
  return LOOPBACK_ADDRS.has(req.socket?.remoteAddress || '')
}

function isAllowedOrigin(req) {
  const origin = req.headers.origin
  if (!origin) return isLoopback(req)
  try {
    const parsed = new URL(origin)
    return LOOPBACK_HOSTS.has(parsed.hostname) && parsed.host === req.headers.host
  } catch {
    return false
  }
}

function opsgridLocalShutdownPlugin() {
  return {
    name: 'opsgrid-local-shutdown',
    configureServer(server) {
      server.middlewares.use('/__opsgrid/health', (req, res) => {
        if (!isLoopback(req)) {
          res.statusCode = 403
          res.setHeader('Content-Type', 'application/json')
          res.end(JSON.stringify({ error: 'Forbidden' }))
          return
        }
        res.statusCode = 200
        res.setHeader('Content-Type', 'application/json')
        res.setHeader('Cache-Control', 'no-store')
        res.end(JSON.stringify({ ok: true, localServer: true }))
      })

      server.middlewares.use('/__opsgrid/shutdown', (req, res) => {
        if (
          req.method !== 'POST' ||
          !isLoopback(req) ||
          req.headers['x-opsgrid-shutdown'] !== '1' ||
          !isAllowedOrigin(req)
        ) {
          res.statusCode = 403
          res.setHeader('Content-Type', 'application/json')
          res.end(JSON.stringify({ error: 'Forbidden' }))
          return
        }

        res.statusCode = 200
        res.setHeader('Content-Type', 'application/json')
        res.setHeader('Cache-Control', 'no-store')
        res.setHeader('Connection', 'close')
        res.end(JSON.stringify({ ok: true, stopped: true }))

        try {
          fs.unlinkSync(PID_FILE)
        } catch {
          // Ignore missing PID file
        }

        setTimeout(() => {
          server.close(() => process.exit(0))
          setTimeout(() => process.exit(0), 500).unref()
        }, 180)
      })
    },
  }
}

// https://vite.dev/config/
export default defineConfig({
  base: './',
  plugins: [react(), opsgridLocalShutdownPlugin()],
  server: {
    host: true,
    allowedHosts: true,
    watch: {
      ignored: ['**/backend/**', '**/node_modules/**']
    }
  },
  build: {
    chunkSizeWarningLimit: 2000,
  }
})
