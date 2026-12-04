import { spawn } from 'node:child_process'
import { randomUUID } from 'node:crypto'
import {
  chmodSync,
  closeSync,
  existsSync,
  lstatSync,
  mkdirSync,
  openSync,
  readFileSync,
  rmSync,
  writeFileSync,
} from 'node:fs'
import { createConnection, createServer, type Server, type Socket } from 'node:net'
import { homedir } from 'node:os'
import { dirname, join } from 'node:path'
import type { ConnectionPool } from '../bridge.ts'

// ---------------------------------------------------------------------------
// Shared Bridge Daemon — Protocol v1
// ---------------------------------------------------------------------------

export const DAEMON_PROTOCOL_VERSION = 1

export interface PresentationSummary {
  presentationId: string
  filePath: string | null
  ready: boolean
  revision: number
  lastSeenAt: number | null
  alive: boolean
}

export interface DaemonInfo {
  protocolVersion: number
  serverVersion: string
  pid: number
  bridgePort: number
  bridgeTls: boolean
  socketPath: string
  connections: number
}

export interface BridgeClient {
  readonly mode: 'in-process' | 'daemon'
  getDaemonInfo(): Promise<DaemonInfo | null>
  listPresentations(): Promise<PresentationSummary[]>
  sendCommand(
    action: string,
    params: Record<string, unknown>,
    presentationId?: string,
    timeoutMs?: number,
  ): Promise<{ presentationId: string; data: unknown }>
  getRevision(presentationId: string): Promise<number>
  bumpRevision(presentationId: string): Promise<number>
  withPresentationLock<T>(presentationId: string, fn: () => Promise<T>): Promise<T>
}

export function defaultRuntimeDir(): string {
  return process.env.POWERPOINT_MCP_RUNTIME_DIR || join(homedir(), '.cache', 'powerpoint-mcp')
}

export function defaultSocketPath(): string {
  return process.env.POWERPOINT_MCP_SOCKET || join(defaultRuntimeDir(), 'daemon.sock')
}

function assertOwnedByCurrentUser(targetPath: string): void {
  if (typeof process.getuid !== 'function') return
  const st = lstatSync(targetPath)
  if (st.uid !== process.getuid()) {
    throw new Error(
      `SECURITY_ERROR: "${targetPath}" is owned by UID ${st.uid}, expected current UID ${process.getuid()}. Refusing to attach.`,
    )
  }
}

export function ensureSecureRuntimeDir(dirPath: string): void {
  mkdirSync(dirPath, { recursive: true, mode: 0o700 })
  try {
    chmodSync(dirPath, 0o700)
  } catch {}
  assertOwnedByCurrentUser(dirPath)
}

// ---------------------------------------------------------------------------
// Per-presentation FIFO lock + revision tracker (shared by daemon & in-process)
// ---------------------------------------------------------------------------

export class PresentationCoordinator {
  private locks = new Map<string, Promise<unknown>>()
  private revisions = new Map<string, number>()

  getRevision(presentationId: string): number {
    return this.revisions.get(presentationId) ?? 1
  }

  bumpRevision(presentationId: string): number {
    const next = this.getRevision(presentationId) + 1
    this.revisions.set(presentationId, next)
    return next
  }

  async withLock<T>(presentationId: string, fn: () => Promise<T>): Promise<T> {
    const prev = this.locks.get(presentationId) ?? Promise.resolve()
    let release!: () => void
    const current = new Promise<void>((resolve) => {
      release = resolve
    })
    const tail = prev.then(() => current)
    this.locks.set(presentationId, tail)
    await prev
    try {
      return await fn()
    } finally {
      release()
      if (this.locks.get(presentationId) === tail) {
        this.locks.delete(presentationId)
      }
    }
  }
}

// ---------------------------------------------------------------------------
// InProcessBridgeClient — wraps a local ConnectionPool directly
// ---------------------------------------------------------------------------

export class InProcessBridgeClient implements BridgeClient {
  readonly mode = 'in-process' as const
  private pool: ConnectionPool
  private coordinator: PresentationCoordinator
  private info: DaemonInfo | null

  constructor(pool: ConnectionPool, coordinator = new PresentationCoordinator(), info: DaemonInfo | null = null) {
    this.pool = pool
    this.coordinator = coordinator
    this.info = info
  }

  async getDaemonInfo(): Promise<DaemonInfo | null> {
    if (!this.info) return null
    return { ...this.info, connections: this.pool.size }
  }

  async listPresentations(): Promise<PresentationSummary[]> {
    const out: PresentationSummary[] = []
    for (const [id, conn] of this.pool.entries()) {
      const liveness = this.pool.getLiveness(id, 60_000)
      out.push({
        presentationId: id,
        filePath: conn.filePath,
        ready: conn.ready,
        revision: this.coordinator.getRevision(id),
        lastSeenAt: liveness.lastSeenAt,
        alive: liveness.alive,
      })
    }
    return out
  }

  async sendCommand(
    action: string,
    params: Record<string, unknown>,
    presentationId?: string,
    timeoutMs?: number,
  ): Promise<{ presentationId: string; data: unknown }> {
    const target = this.pool.resolveTarget(presentationId)
    const data = await this.pool.sendCommand(action, params, target.ws, timeoutMs)
    return { presentationId: target.presentationId, data }
  }

  async getRevision(presentationId: string): Promise<number> {
    return this.coordinator.getRevision(presentationId)
  }

  async bumpRevision(presentationId: string): Promise<number> {
    return this.coordinator.bumpRevision(presentationId)
  }

  withPresentationLock<T>(presentationId: string, fn: () => Promise<T>): Promise<T> {
    return this.coordinator.withLock(presentationId, fn)
  }
}

// ---------------------------------------------------------------------------
// IPC Wire Protocol (NDJSON over 0600 Unix domain socket)
// ---------------------------------------------------------------------------

interface IpcRequest {
  id: string
  protocolVersion: number
  method: 'hello' | 'listPresentations' | 'sendCommand' | 'getRevision' | 'bumpRevision' | 'shutdown'
  params?: Record<string, unknown>
}

interface IpcResponse {
  id: string
  ok: boolean
  data?: unknown
  error?: string
  code?: string
}

export interface DaemonIpcServerHandle {
  socketPath: string
  server: Server
  close(): Promise<void>
}

/**
 * Start the daemon IPC server on a 0600 Unix socket inside a 0700 owner-only directory.
 */
export async function startDaemonIpcServer(options: {
  socketPath?: string
  pool: ConnectionPool
  coordinator?: PresentationCoordinator
  serverVersion: string
  bridgePort: number
  bridgeTls: boolean
  onShutdown?: () => void
}): Promise<DaemonIpcServerHandle> {
  const socketPath = options.socketPath ?? defaultSocketPath()
  const dir = dirname(socketPath)
  ensureSecureRuntimeDir(dir)

  // Stale socket check with ownership validation
  if (existsSync(socketPath)) {
    assertOwnedByCurrentUser(socketPath)
    const alive = await probeUnixSocket(socketPath)
    if (alive) {
      throw new Error(`DAEMON_ALREADY_RUNNING: Active daemon already listening on ${socketPath}`)
    }
    rmSync(socketPath, { force: true })
  }

  const coordinator = options.coordinator ?? new PresentationCoordinator()
  const inProcess = new InProcessBridgeClient(options.pool, coordinator, {
    protocolVersion: DAEMON_PROTOCOL_VERSION,
    serverVersion: options.serverVersion,
    pid: process.pid,
    bridgePort: options.bridgePort,
    bridgeTls: options.bridgeTls,
    socketPath,
    connections: options.pool.size,
  })

  const server = createServer((socket: Socket) => {
    let buffer = ''
    socket.on('data', (chunk: Buffer) => {
      buffer += chunk.toString('utf8')
      let nl = buffer.indexOf('\n')
      while (nl !== -1) {
        const line = buffer.slice(0, nl).trim()
        buffer = buffer.slice(nl + 1)
        if (line) {
          void handleIpcLine(line, socket, inProcess, options.onShutdown)
        }
        nl = buffer.indexOf('\n')
      }
    })
  })

  await new Promise<void>((resolve, reject) => {
    server.once('error', reject)
    server.listen(socketPath, () => {
      try {
        chmodSync(socketPath, 0o600)
      } catch {}
      resolve()
    })
  })

  return {
    socketPath,
    server,
    close: () =>
      new Promise<void>((resolve) => {
        server.close(() => {
          rmSync(socketPath, { force: true })
          resolve()
        })
      }),
  }
}

async function handleIpcLine(
  line: string,
  socket: Socket,
  backend: InProcessBridgeClient,
  onShutdown?: () => void,
): Promise<void> {
  let req: IpcRequest
  try {
    req = JSON.parse(line) as IpcRequest
  } catch {
    return
  }

  const reply = (res: IpcResponse) => {
    if (!socket.destroyed) {
      socket.write(`${JSON.stringify(res)}\n`)
    }
  }

  if (req.protocolVersion !== DAEMON_PROTOCOL_VERSION) {
    reply({
      id: req.id,
      ok: false,
      code: 'PROTOCOL_MISMATCH',
      error: `Daemon protocol mismatch: client v${req.protocolVersion} vs daemon v${DAEMON_PROTOCOL_VERSION}. Restart daemon with --daemon-stop.`,
    })
    return
  }

  try {
    if (req.method === 'hello') {
      const info = await backend.getDaemonInfo()
      reply({ id: req.id, ok: true, data: info })
    } else if (req.method === 'listPresentations') {
      const list = await backend.listPresentations()
      reply({ id: req.id, ok: true, data: list })
    } else if (req.method === 'sendCommand') {
      const p = req.params ?? {}
      const action = String(p.action ?? '')
      const cmdParams = (p.params ?? {}) as Record<string, unknown>
      const presId = typeof p.presentationId === 'string' ? p.presentationId : undefined
      const timeoutMs = typeof p.timeoutMs === 'number' ? p.timeoutMs : undefined
      const result = await backend.sendCommand(action, cmdParams, presId, timeoutMs)
      reply({ id: req.id, ok: true, data: result })
    } else if (req.method === 'getRevision') {
      const presId = String(req.params?.presentationId ?? '')
      reply({ id: req.id, ok: true, data: await backend.getRevision(presId) })
    } else if (req.method === 'bumpRevision') {
      const presId = String(req.params?.presentationId ?? '')
      reply({ id: req.id, ok: true, data: await backend.bumpRevision(presId) })
    } else if (req.method === 'shutdown') {
      reply({ id: req.id, ok: true, data: { stopping: true } })
      setTimeout(() => onShutdown?.(), 20)
    } else {
      reply({ id: req.id, ok: false, code: 'UNKNOWN_METHOD', error: `Unknown IPC method: ${String(req.method)}` })
    }
  } catch (err) {
    reply({
      id: req.id,
      ok: false,
      error: err instanceof Error ? err.message : String(err),
    })
  }
}

export function probeUnixSocket(socketPath: string, timeoutMs = 600): Promise<boolean> {
  return new Promise((resolve) => {
    if (!existsSync(socketPath)) {
      resolve(false)
      return
    }
    const sock = createConnection(socketPath)
    const timer = setTimeout(() => {
      sock.destroy()
      resolve(false)
    }, timeoutMs)
    sock.once('connect', () => {
      clearTimeout(timer)
      sock.destroy()
      resolve(true)
    })
    sock.once('error', () => {
      clearTimeout(timer)
      resolve(false)
    })
  })
}

export async function ipcCall<T = unknown>(
  socketPath: string,
  method: IpcRequest['method'],
  params?: Record<string, unknown>,
  options?: { timeoutMs?: number; protocolVersion?: number },
): Promise<T> {
  if (existsSync(socketPath)) {
    assertOwnedByCurrentUser(socketPath)
  }
  const timeoutMs = options?.timeoutMs ?? 35_000
  const protocolVersion = options?.protocolVersion ?? DAEMON_PROTOCOL_VERSION
  const id = randomUUID()

  return new Promise<T>((resolve, reject) => {
    const sock = createConnection(socketPath)
    let buf = ''
    const timer = setTimeout(() => {
      sock.destroy()
      reject(new Error(`Daemon IPC timeout after ${timeoutMs}ms (${method})`))
    }, timeoutMs)

    sock.once('error', (err) => {
      clearTimeout(timer)
      reject(err)
    })

    sock.once('connect', () => {
      const req: IpcRequest = { id, protocolVersion, method, ...(params ? { params } : {}) }
      sock.write(`${JSON.stringify(req)}\n`)
    })

    sock.on('data', (chunk: Buffer) => {
      buf += chunk.toString('utf8')
      const nl = buf.indexOf('\n')
      if (nl === -1) return
      const line = buf.slice(0, nl).trim()
      clearTimeout(timer)
      sock.destroy()
      try {
        const res = JSON.parse(line) as IpcResponse
        if (res.ok) resolve(res.data as T)
        else reject(new Error(res.error || 'Daemon IPC error'))
      } catch (err) {
        reject(err instanceof Error ? err : new Error(String(err)))
      }
    })
  })
}

/**
 * Atomically ensure a single shared daemon is running for `socketPath`.
 * Concurrent callers race on an exclusive lockfile so only one daemon spawns.
 */
export async function ensureDaemonRunning(options: {
  socketPath?: string
  serverEntryPath: string
  extraArgs?: string[]
  env?: NodeJS.ProcessEnv
  waitTimeoutMs?: number
}): Promise<DaemonInfo> {
  const socketPath = options.socketPath ?? defaultSocketPath()
  const dir = dirname(socketPath)
  ensureSecureRuntimeDir(dir)

  // Fast path: daemon already healthy
  if (await probeUnixSocket(socketPath)) {
    return ipcCall<DaemonInfo>(socketPath, 'hello')
  }

  const lockPath = `${socketPath}.spawn.lock`
  let acquiredLock = false
  try {
    const fd = openSync(lockPath, 'wx', 0o600)
    writeFileSync(fd, String(process.pid))
    closeSync(fd)
    acquiredLock = true
  } catch (err) {
    const code = (err as NodeJS.ErrnoException).code
    if (code !== 'EEXIST') throw err
    // Check for stale lock (>15s old)
    try {
      const st = lstatSync(lockPath)
      if (Date.now() - st.mtimeMs > 15_000) {
        rmSync(lockPath, { force: true })
        const fd = openSync(lockPath, 'wx', 0o600)
        writeFileSync(fd, String(process.pid))
        closeSync(fd)
        acquiredLock = true
      }
    } catch {}
  }

  const waitTimeoutMs = options.waitTimeoutMs ?? 8_000
  const deadline = Date.now() + waitTimeoutMs

  try {
    if (acquiredLock) {
      // Double-check after winning lock
      if (!(await probeUnixSocket(socketPath))) {
        const nodeArgs = options.serverEntryPath.endsWith('.ts')
          ? ['--experimental-strip-types', options.serverEntryPath, '--daemon', ...(options.extraArgs ?? [])]
          : [options.serverEntryPath, '--daemon', ...(options.extraArgs ?? [])]

        const child = spawn(process.execPath, nodeArgs, {
          detached: true,
          stdio: 'ignore',
          env: {
            ...process.env,
            ...options.env,
            POWERPOINT_MCP_SOCKET: socketPath,
          },
        })
        child.unref()
      }
    }

    while (Date.now() < deadline) {
      if (await probeUnixSocket(socketPath, 300)) {
        return await ipcCall<DaemonInfo>(socketPath, 'hello', undefined, { timeoutMs: 3_000 })
      }
      await new Promise((r) => setTimeout(r, 100))
    }

    throw new Error(
      `DAEMON_START_TIMEOUT: Bridge daemon did not become ready at ${socketPath} within ${waitTimeoutMs}ms`,
    )
  } finally {
    if (acquiredLock) {
      try {
        const ownerPid = readFileSync(lockPath, 'utf8').trim()
        if (ownerPid === String(process.pid)) rmSync(lockPath, { force: true })
      } catch {}
    }
  }
}

export class DaemonBridgeClient implements BridgeClient {
  readonly mode = 'daemon' as const
  private socketPath: string
  private coordinator = new PresentationCoordinator()

  constructor(socketPath = defaultSocketPath()) {
    this.socketPath = socketPath
  }

  async getDaemonInfo(): Promise<DaemonInfo | null> {
    try {
      return await ipcCall<DaemonInfo>(this.socketPath, 'hello', undefined, { timeoutMs: 2_000 })
    } catch {
      return null
    }
  }

  async listPresentations(): Promise<PresentationSummary[]> {
    return ipcCall<PresentationSummary[]>(this.socketPath, 'listPresentations')
  }

  async sendCommand(
    action: string,
    params: Record<string, unknown>,
    presentationId?: string,
    timeoutMs?: number,
  ): Promise<{ presentationId: string; data: unknown }> {
    return ipcCall<{ presentationId: string; data: unknown }>(
      this.socketPath,
      'sendCommand',
      { action, params, presentationId, timeoutMs },
      { timeoutMs: (timeoutMs ?? 30_000) + 5_000 },
    )
  }

  async getRevision(presentationId: string): Promise<number> {
    return ipcCall<number>(this.socketPath, 'getRevision', { presentationId })
  }

  async bumpRevision(presentationId: string): Promise<number> {
    return ipcCall<number>(this.socketPath, 'bumpRevision', { presentationId })
  }

  withPresentationLock<T>(presentationId: string, fn: () => Promise<T>): Promise<T> {
    return this.coordinator.withLock(presentationId, fn)
  }
}

// ---------------------------------------------------------------------------
// 5-Layer Diagnostics Engine (`deck_status`)
// ---------------------------------------------------------------------------

export interface DiagnosticLayer {
  layer: 'server' | 'daemon' | 'addin' | 'powerpoint' | 'deck'
  status: 'ok' | 'warn' | 'error'
  detail: string
  fix?: string
}

export interface DeckStatusReport {
  healthy: boolean
  serverVersion: string
  nodeVersion: string
  transportMode: string
  layers: DiagnosticLayer[]
  presentations: PresentationSummary[]
  capabilities?: Record<string, boolean>
  nextAction?: string
}

export async function diagnoseBridgeStatus(options: {
  bridge: BridgeClient
  serverVersion: string
  transportMode: string
  probeCapabilities?: boolean
}): Promise<DeckStatusReport> {
  const layers: DiagnosticLayer[] = []
  const nodeMajor = Number.parseInt(process.versions.node.split('.')[0] ?? '0', 10)

  // Layer 1: Server
  layers.push(
    nodeMajor >= 24
      ? {
          layer: 'server',
          status: 'ok',
          detail: `powerpoint-mcp v${options.serverVersion} (${options.transportMode}, Node ${process.versions.node})`,
        }
      : {
          layer: 'server',
          status: 'warn',
          detail: `Node ${process.versions.node} detected (requires >=24)`,
          fix: 'Switch to Node 24 (`nvm use` or install Node >=24).',
        },
  )

  // Layer 2: Daemon / Bridge
  const daemonInfo = await options.bridge.getDaemonInfo()
  let presentations: PresentationSummary[] = []
  let daemonHealthy = true
  if (options.bridge.mode === 'daemon') {
    if (!daemonInfo) {
      daemonHealthy = false
      layers.push({
        layer: 'daemon',
        status: 'error',
        detail: 'Shared bridge daemon is not reachable.',
        fix: 'Start the daemon (`node dist/index.cjs --daemon`) or reconnect STDIO with `--bridge`.',
      })
    } else {
      layers.push({
        layer: 'daemon',
        status: 'ok',
        detail: `Attached to shared daemon pid=${daemonInfo.pid} (protocol v${daemonInfo.protocolVersion}, bridge :${daemonInfo.bridgePort})`,
      })
    }
  } else {
    layers.push({
      layer: 'daemon',
      status: 'ok',
      detail: daemonInfo
        ? `In-process bridge active on port ${daemonInfo.bridgePort}`
        : 'In-process bridge pool active',
    })
  }

  // Layer 3: Add-in WebSocket connection
  if (daemonHealthy) {
    try {
      presentations = await options.bridge.listPresentations()
    } catch (err) {
      layers.push({
        layer: 'addin',
        status: 'error',
        detail: `Failed to query bridge connections: ${err instanceof Error ? err.message : String(err)}`,
        fix: 'Restart the bridge daemon with `--daemon-stop` and retry.',
      })
      return {
        healthy: false,
        serverVersion: options.serverVersion,
        nodeVersion: process.versions.node,
        transportMode: options.transportMode,
        layers,
        presentations: [],
        nextAction: layers[layers.length - 1]!.fix,
      }
    }
  }

  if (!daemonHealthy) {
    layers.push({
      layer: 'addin',
      status: 'error',
      detail: 'Skipped — bridge daemon is offline.',
    })
    layers.push({
      layer: 'powerpoint',
      status: 'error',
      detail: 'Skipped — bridge daemon is offline.',
    })
    layers.push({
      layer: 'deck',
      status: 'error',
      detail:
        'No live presentations available (offline .pptx targets still work via deck_read/deck_render/deck_check).',
    })
  } else if (presentations.length === 0) {
    layers.push({
      layer: 'addin',
      status: 'error',
      detail: 'No PowerPoint add-in connected to bridge.',
      fix: 'Open PowerPoint, open a presentation, and click the "PowerPoint MCP" taskpane button (run `npm run sideload` first if not installed). For offline .pptx files, pass target: { filePath }.',
    })
    layers.push({
      layer: 'powerpoint',
      status: 'warn',
      detail: 'Cannot probe Office.js capabilities until an add-in connects.',
    })
    layers.push({
      layer: 'deck',
      status: 'warn',
      detail: '0 live presentations connected.',
    })
  } else {
    const aliveCount = presentations.filter((p) => p.alive).length
    layers.push({
      layer: 'addin',
      status: aliveCount > 0 ? 'ok' : 'warn',
      detail: `${presentations.length} add-in connection(s) (${aliveCount} alive)`,
    })

    // Layer 4: PowerPoint host & capabilities
    let capabilities: Record<string, boolean> | undefined
    if (options.probeCapabilities !== false) {
      try {
        const res = await options.bridge.sendCommand('getCapabilities', {}, presentations[0]!.presentationId, 5_000)
        if (res.data && typeof res.data === 'object') {
          capabilities = res.data as Record<string, boolean>
        }
        layers.push({
          layer: 'powerpoint',
          status: 'ok',
          detail: capabilities
            ? `Office.js host responsive (supported sets: ${
                Object.entries(capabilities)
                  .filter(([, v]) => v)
                  .map(([k]) => k)
                  .join(', ') || 'probed'
              })`
            : 'Office.js host responsive',
        })
      } catch {
        // Fallback: older add-in without getCapabilities — still mark warn with detail
        layers.push({
          layer: 'powerpoint',
          status: 'warn',
          detail: 'Connected add-in did not answer getCapabilities (legacy add-in or standalone browser mode).',
        })
      }
    } else {
      layers.push({
        layer: 'powerpoint',
        status: 'ok',
        detail: 'Capability probe skipped.',
      })
    }

    // Layer 5: Deck
    layers.push({
      layer: 'deck',
      status: 'ok',
      detail: `${presentations.length} presentation(s) ready: ${presentations.map((p) => p.presentationId).join(', ')}`,
    })

    const hasError = layers.some((l) => l.status === 'error')
    const firstFix = layers.find((l) => l.status === 'error')?.fix ?? layers.find((l) => l.status === 'warn')?.fix
    return {
      healthy: !hasError,
      serverVersion: options.serverVersion,
      nodeVersion: process.versions.node,
      transportMode: options.transportMode,
      layers,
      presentations,
      ...(capabilities ? { capabilities } : {}),
      ...(firstFix ? { nextAction: firstFix } : {}),
    }
  }

  const hasError = layers.some((l) => l.status === 'error')
  const firstFix = layers.find((l) => l.status === 'error')?.fix ?? layers.find((l) => l.status === 'warn')?.fix
  return {
    healthy: !hasError,
    serverVersion: options.serverVersion,
    nodeVersion: process.versions.node,
    transportMode: options.transportMode,
    layers,
    presentations,
    ...(firstFix ? { nextAction: firstFix } : {}),
  }
}
