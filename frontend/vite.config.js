import crypto from 'node:crypto'
import fs from 'node:fs'
import os from 'node:os'
import path from 'node:path'
import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'

const PID_FILE = '/tmp/opsgrid-workbench.pid'
const LOOPBACK_ADDRS = new Set(['127.0.0.1', '::1', '::ffff:127.0.0.1'])
const LOOPBACK_HOSTS = new Set(['localhost', '127.0.0.1'])
const VAULT_MAGIC = Buffer.from('OGV1', 'ascii')
const VAULT_USER_ID_RE = /^[a-zA-Z0-9_-]{8,64}$/
const MAX_VAULT_BODY_BYTES = 100 * 1024 * 1024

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

function getDiskVaultDir() {
  return (
    process.env.OPSGRID_VAULT_DIR ||
    path.join(os.homedir(), 'Library', 'Application Support', 'OpsGridWorkbench', 'vault')
  )
}

function ensureDiskVaultDir() {
  const dir = getDiskVaultDir()
  fs.mkdirSync(dir, { recursive: true, mode: 0o700 })
  try {
    fs.chmodSync(dir, 0o700)
  } catch {
    // Ignore chmod failures on filesystems that don't support POSIX modes
  }
  return dir
}

function writeFileAtomic(targetPath, data, mode = 0o600) {
  const tmpPath = `${targetPath}.${process.pid}.${Date.now()}.tmp`
  fs.writeFileSync(tmpPath, data, { mode })
  fs.renameSync(tmpPath, targetPath)
  try {
    fs.chmodSync(targetPath, mode)
  } catch {
    // Ignore chmod failures
  }
}

function getOrCreateMasterKey(dir) {
  const keyPath = path.join(dir, '.vault.key')
  if (fs.existsSync(keyPath)) {
    const existing = fs.readFileSync(keyPath)
    if (existing.length === 32) return existing
  }
  const generated = crypto.randomBytes(32)
  writeFileAtomic(keyPath, generated, 0o600)
  return generated
}

function deriveUserDiskKey(masterKey, userId) {
  return Buffer.from(
    crypto.hkdfSync('sha256', masterKey, userId, 'opsgrid-student-courses-disk-vault-v1', 32)
  )
}

function extractAuthorizedUserId(req) {
  if (!isLoopback(req) || !isAllowedOrigin(req) || req.headers['x-opsgrid-vault'] !== '1') {
    return { status: 403, error: 'Forbidden' }
  }
  const userId = String(req.headers['x-opsgrid-user'] || '').trim()
  if (!VAULT_USER_ID_RE.test(userId)) {
    return { status: 401, error: 'Unauthorized' }
  }
  const authHeader = String(req.headers.authorization || '')
  const match = authHeader.match(/^Bearer\s+(.+)$/i)
  if (!match) {
    return { status: 401, error: 'Unauthorized' }
  }
  const parts = match[1].trim().split('.')
  if (parts.length !== 3) {
    return { status: 401, error: 'Unauthorized' }
  }
  try {
    const payloadJson = Buffer.from(parts[1], 'base64url').toString('utf8')
    const payload = JSON.parse(payloadJson)
    if (!payload || payload.sub !== userId) {
      return { status: 401, error: 'Unauthorized' }
    }
    if (payload.exp && Number(payload.exp) * 1000 <= Date.now() - 60000) {
      return { status: 401, error: 'Unauthorized' }
    }
    return { ok: true, userId }
  } catch {
    return { status: 401, error: 'Unauthorized' }
  }
}

function encryptVaultBuffer(plainBuf, key, userId) {
  const iv = crypto.randomBytes(12)
  const cipher = crypto.createCipheriv('aes-256-gcm', key, iv)
  cipher.setAAD(Buffer.from(`${userId}:student-courses-v1`, 'utf8'))
  const encrypted = Buffer.concat([cipher.update(plainBuf), cipher.final()])
  const authTag = cipher.getAuthTag()
  return Buffer.concat([VAULT_MAGIC, iv, authTag, encrypted])
}

function decryptVaultBuffer(encBuf, key, userId) {
  if (!Buffer.isBuffer(encBuf) || encBuf.length <= 32) {
    throw new Error('Encrypted vault file is truncated.')
  }
  if (!encBuf.subarray(0, 4).equals(VAULT_MAGIC)) {
    throw new Error('Invalid encrypted vault header.')
  }
  const iv = encBuf.subarray(4, 16)
  const authTag = encBuf.subarray(16, 32)
  const ciphertext = encBuf.subarray(32)
  const decipher = crypto.createDecipheriv('aes-256-gcm', key, iv)
  decipher.setAAD(Buffer.from(`${userId}:student-courses-v1`, 'utf8'))
  decipher.setAuthTag(authTag)
  return Buffer.concat([decipher.update(ciphertext), decipher.final()])
}

function readRequestBody(req, maxBytes = MAX_VAULT_BODY_BYTES) {
  return new Promise((resolve, reject) => {
    const chunks = []
    let total = 0
    let done = false
    req.on('data', (chunk) => {
      if (done) return
      total += chunk.length
      if (total > maxBytes) {
        done = true
        reject({ status: 413, error: 'Vault payload exceeds maximum allowed size.' })
        req.destroy()
        return
      }
      chunks.push(chunk)
    })
    req.on('end', () => {
      if (done) return
      done = true
      resolve(Buffer.concat(chunks))
    })
    req.on('error', (err) => {
      if (done) return
      done = true
      reject({ status: 400, error: err?.message || 'Failed reading request body.' })
    })
  })
}

function sendJson(res, statusCode, payload) {
  res.statusCode = statusCode
  res.setHeader('Content-Type', 'application/json')
  res.setHeader('Cache-Control', 'no-store')
  res.end(JSON.stringify(payload))
}

function opsgridLocalDiskVaultPlugin() {
  return {
    name: 'opsgrid-local-disk-vault',
    configureServer(server) {
      server.middlewares.use('/__opsgrid/vault/student-courses', async (req, res) => {
        const subUrl = (req.url || '/').split('?')[0]
        const isMeta = subUrl === '/meta'
        const isRoot = subUrl === '/' || subUrl === ''
        if (!isMeta && !isRoot) {
          sendJson(res, 404, { error: 'Not found' })
          return
        }

        const auth = extractAuthorizedUserId(req)
        if (!auth.ok) {
          sendJson(res, auth.status, { error: auth.error })
          return
        }

        const { userId } = auth
        let dir
        try {
          dir = ensureDiskVaultDir()
        } catch (err) {
          sendJson(res, 500, { error: err?.message || 'Failed accessing local vault directory.' })
          return
        }

        const userEncPath = path.join(dir, `student_courses_${userId}.enc`)
        const userMetaPath = path.join(dir, `student_courses_${userId}.meta.json`)
        const sharedEncPath = path.join(dir, 'student_courses_shared.enc')
        const sharedMetaPath = path.join(dir, 'student_courses_shared.meta.json')

        const resolveReadTarget = () => {
          if (fs.existsSync(userEncPath)) {
            return { encPath: userEncPath, metaPath: userMetaPath, keyScope: userId }
          }
          if (fs.existsSync(sharedEncPath)) {
            return { encPath: sharedEncPath, metaPath: sharedMetaPath, keyScope: 'shared' }
          }
          return { encPath: userEncPath, metaPath: userMetaPath, keyScope: userId }
        }

        if (isMeta) {
          if (req.method !== 'GET') {
            sendJson(res, 405, { error: 'Method not allowed' })
            return
          }
          const target = resolveReadTarget()
          const exists = fs.existsSync(target.encPath)
          let meta = { count: 0, savedAt: '', byteLength: 0 }
          if (exists && fs.existsSync(target.metaPath)) {
            try {
              const parsed = JSON.parse(fs.readFileSync(target.metaPath, 'utf8'))
              meta = {
                count: Number(parsed?.count || 0) || 0,
                savedAt: String(parsed?.savedAt || ''),
                byteLength: Number(parsed?.byteLength || 0) || 0
              }
            } catch {
              // Ignore corrupted meta sidecar; still report file exists
            }
          }
          sendJson(res, 200, {
            ok: true,
            available: true,
            exists,
            count: exists ? meta.count : 0,
            savedAt: exists ? meta.savedAt : '',
            byteLength: exists ? meta.byteLength : 0
          })
          return
        }

        if (req.method === 'GET') {
          const target = resolveReadTarget()
          if (!fs.existsSync(target.encPath)) {
            res.statusCode = 204
            res.setHeader('Cache-Control', 'no-store')
            res.end()
            return
          }
          try {
            const masterKey = getOrCreateMasterKey(dir)
            const readKey = deriveUserDiskKey(masterKey, target.keyScope)
            const encBuf = fs.readFileSync(target.encPath)
            const plainBuf = decryptVaultBuffer(encBuf, readKey, target.keyScope)
            let savedAt = ''
            let count = ''
            if (fs.existsSync(target.metaPath)) {
              try {
                const parsed = JSON.parse(fs.readFileSync(target.metaPath, 'utf8'))
                savedAt = String(parsed?.savedAt || '')
                count = String(Number(parsed?.count || 0) || 0)
              } catch {
                // ignore
              }
            }
            res.statusCode = 200
            res.setHeader('Content-Type', 'application/gzip')
            res.setHeader('Cache-Control', 'no-store')
            if (savedAt) res.setHeader('X-Vault-Saved-At', savedAt)
            if (count) res.setHeader('X-Vault-Count', count)
            res.end(plainBuf)
          } catch {
            sendJson(res, 422, { error: 'Encrypted disk vault integrity check failed.' })
          }
          return
        }

        if (req.method === 'POST') {
          try {
            const plainBuf = await readRequestBody(req)
            const masterKey = getOrCreateMasterKey(dir)
            const userKey = deriveUserDiskKey(masterKey, userId)
            const encBuf = encryptVaultBuffer(plainBuf, userKey, userId)
            const savedAt = new Date().toISOString()
            const count = Number(req.headers['x-vault-count'] || 0) || 0
            const meta = {
              count,
              savedAt,
              byteLength: plainBuf.length,
              format: 'OGV1'
            }
            writeFileAtomic(userEncPath, encBuf, 0o600)
            writeFileAtomic(userMetaPath, JSON.stringify(meta), 0o600)
            sendJson(res, 200, { ok: true, count, savedAt, byteLength: plainBuf.length })
          } catch (err) {
            const status = Number(err?.status) || 500
            sendJson(res, status, { error: err?.error || err?.message || 'Failed writing encrypted disk vault.' })
          }
          return
        }

        if (req.method === 'DELETE') {
          try {
            for (const p of [userEncPath, userMetaPath, sharedEncPath, sharedMetaPath]) {
              if (fs.existsSync(p)) fs.unlinkSync(p)
            }
            sendJson(res, 200, { ok: true, cleared: true })
          } catch (err) {
            sendJson(res, 500, { error: err?.message || 'Failed clearing local disk vault.' })
          }
          return
        }

        sendJson(res, 405, { error: 'Method not allowed' })
      })
    },
  }
}

// https://vite.dev/config/
export default defineConfig({
  base: './',
  plugins: [react(), opsgridLocalShutdownPlugin(), opsgridLocalDiskVaultPlugin()],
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
