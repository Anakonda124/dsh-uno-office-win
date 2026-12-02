// Bridge between DSH tools and the LibreOffice UNO python runtime.
//
// Fork of dsh-uno-office (MIT) that also locates LibreOffice and its bundled
// python on Windows, launches a headless soffice on an isolated user profile,
// and passes the same environment through to py/uno_bridge.py.
import { execFileSync, spawn } from 'node:child_process'
import { existsSync } from 'node:fs'
import { homedir } from 'node:os'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'

const here = dirname(fileURLToPath(import.meta.url))

export const BRIDGE = join(here, '..', 'py', 'uno_bridge.py')

const DEFAULT_TIMEOUT_MS = 180_000

function windowsProgramDirs() {
  const out = []
  for (const key of ['ProgramFiles', 'ProgramW6432', 'ProgramFiles(x86)']) {
    const base = process.env[key]
    if (base) out.push(join(base, 'LibreOffice', 'program'))
  }
  if (process.env.LOCALAPPDATA) {
    out.push(join(process.env.LOCALAPPDATA, 'Programs', 'LibreOffice', 'program'))
  }
  return out
}

const unoCheckCache = new Map()

function canImportUno(python) {
  if (unoCheckCache.has(python)) return unoCheckCache.get(python)
  let ok = false
  try {
    execFileSync(python, ['-c', 'import uno'], { stdio: 'ignore', timeout: 20_000 })
    ok = true
  } catch {
    ok = false
  }
  unoCheckCache.set(python, ok)
  return ok
}

function pythonCandidates() {
  const out = [process.env.DSH_UNO_PYTHON]
  if (process.platform === 'win32') {
    for (const dir of windowsProgramDirs()) out.push(join(dir, 'python.exe'))
  }
  out.push(join(homedir(), 'libreoffice-python/Resources/python'))
  out.push('/Applications/LibreOffice.app/Contents/Resources/python')
  out.push('/usr/bin/python3')
  out.push('python3')
  return out.filter(Boolean)
}

// A bare command name (no separator) is resolved through PATH by the OS.
function candidatePath(c) {
  if (c.includes('/') || c.includes('\\')) return existsSync(c) ? c : null
  return c
}

export function findUnoPython() {
  for (const raw of pythonCandidates()) {
    const p = candidatePath(raw)
    if (p && canImportUno(p)) return p
  }
  return null
}

function registrySoffice() {
  if (process.platform !== 'win32') return null
  const keys = [
    'HKLM\\SOFTWARE\\LibreOffice\\UNO\\InstallPath',
    'HKLM\\SOFTWARE\\WOW6432Node\\LibreOffice\\UNO\\InstallPath',
    'HKCU\\SOFTWARE\\LibreOffice\\UNO\\InstallPath',
  ]
  for (const key of keys) {
    try {
      const out = execFileSync('reg', ['query', key, '/ve'], { encoding: 'utf8', timeout: 10_000 })
      const match = /REG_SZ\s+(.+?)\s*$/m.exec(out)
      if (match) {
        const exe = join(match[1], 'soffice.exe')
        if (existsSync(exe)) return exe
      }
    } catch { /* key missing */ }
  }
  return null
}

export function findSoffice() {
  const out = [process.env.DSH_UNO_SOFFICE]
  if (process.platform === 'win32') {
    for (const dir of windowsProgramDirs()) out.push(join(dir, 'soffice.exe'))
  }
  out.push('/Applications/LibreOffice.app/Contents/MacOS/soffice')
  out.push('/usr/bin/soffice')
  out.push('/usr/lib/libreoffice/program/soffice')
  for (const c of out) {
    if (c && existsSync(c)) return c
  }
  return registrySoffice()
}

/**
 * Run one bridge command. Payload is JSON-serializable; the result is the
 * parsed JSON emitted by uno_bridge.py on stdout (single JSON doc).
 */
export function bridge(command, payload = {}, { timeoutMs = DEFAULT_TIMEOUT_MS } = {}) {
  const python = findUnoPython()
  if (!python) {
    return Promise.reject(new Error(
      'LibreOffice UNO python not found. Install LibreOffice (its bundled ' +
      '<install>\\program\\python.exe must be able to "import uno"), or set ' +
      'DSH_UNO_PYTHON to such an interpreter.'))
  }
  const env = {
    ...process.env,
    DSH_UNO_PYTHON: python,
    // Keep the child on UTF-8 regardless of the Windows ANSI code page: the
    // bridge speaks JSON in UTF-8 on stdin and must answer the same way.
    PYTHONIOENCODING: 'utf-8',
    PYTHONUTF8: '1',
  }
  const soffice = findSoffice()
  if (soffice) env.DSH_UNO_SOFFICE = soffice
  return new Promise((resolve, reject) => {
    const child = spawn(python, [BRIDGE, command], {
      stdio: ['pipe', 'pipe', 'pipe'],
      env,
      windowsHide: true,
    })
    let out = ''
    let err = ''
    child.stdout.setEncoding('utf8')
    child.stderr.setEncoding('utf8')
    const timer = setTimeout(() => {
      child.kill('SIGKILL')
      reject(new Error(`uno_bridge ${command} timed out after ${timeoutMs}ms`))
    }, timeoutMs)
    child.stdout.on('data', (d) => { out += d })
    child.stderr.on('data', (d) => { err += d })
    child.on('error', (e) => { clearTimeout(timer); reject(e) })
    child.on('close', (code) => {
      clearTimeout(timer)
      const text = out.trim()
      if (code === 0 && text) {
        try {
          const parsed = JSON.parse(text)
          if (parsed && parsed.ok === false) {
            reject(new Error(parsed.error || 'uno_bridge failed'))
          } else {
            resolve(parsed)
          }
          return
        } catch { /* fall through to error below */ }
      }
      reject(new Error(
        `uno_bridge ${command} exited with code ${code}: ${(err || text || 'no output').slice(-2000)}`))
    })
    child.stdin.end(JSON.stringify(payload))
  })
}
