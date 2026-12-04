import { spawn } from 'node:child_process'
import { randomUUID } from 'node:crypto'
import {
  chmodSync,
  closeSync,
  constants,
  existsSync,
  lstatSync,
  mkdirSync,
  openSync,
  readFileSync,
  renameSync,
  rmSync,
  writeSync,
} from 'node:fs'
import { createConnection, createServer, type Server, type Socket } from 'node:net'
import { homedir } from 'node:os'
import { dirname, join, resolve } from 'node:path'
import { StringDecoder } from 'node:string_decoder'
import { z } from 'zod'
import { CommandOutcomeError, type ConnectionPool } from '../bridge.ts'
import {
  type CombinedGateResult,
  type IssuedReviewBundle,
  type IssueReviewBundleOptions,
  type QualityReport,
  VerdictStore,
  type VisualVerdictInput,
} from './quality-engine.ts'

// ---------------------------------------------------------------------------
// Shared Bridge Daemon — Protocol v1
// ---------------------------------------------------------------------------

export const DAEMON_PROTOCOL_VERSION = 1
const MAX_IPC_LINE_BYTES = 16 * 1024 * 1024 // 16 MiB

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

export interface TransactionRequest {
  action: string
  params: Record<string, unknown>
  presentationId?: string
  expectedRevision?: number
  mutating?: boolean
  timeoutMs?: number
}

export interface TransactionResult {
  data: unknown
  presentationId: string
  revision: number
}

export interface BridgeClient {
  readonly mode: 'in-process' | 'daemon'
  listPresentations(): Promise<PresentationSummary[]>
  sendCommand(
    action: string,
    params: Record<string, unknown>,
    presentationId?: string,
    timeoutMs?: number,
  ): Promise<{ data: unknown; presentationId: string; revision: number }>
  /**
   * Execute a command atomically under the daemon-owned per-presentation FIFO lock,
   * checking `expectedRevision` and advancing the revision on mutation inside one lock.
   */
  executeTransaction(req: TransactionRequest): Promise<TransactionResult>
  getRevision(presentationId: string): Promise<number>
  bumpRevision(presentationId: string): Promise<number>
  withPresentationLock<T>(presentationId: string, fn: () => Promise<T>): Promise<T>
  getDaemonInfo(): Promise<DaemonInfo | null>
  /** Authoritative shared visual-review bundle & verdict store (daemon-owned in multi-client mode). */
  issueReviewBundle(deckKey: string, deckRevision: string, opts?: IssueReviewBundleOptions): Promise<IssuedReviewBundle>
  submitVisualVerdict(params: {
    deckKey: string
    currentRevision: string
    tier1Report: QualityReport
    input: VisualVerdictInput
    passThreshold?: number
  }): Promise<CombinedGateResult>
  getValidVerdict(
    deckKey: string,
    currentRevision: string,
    options?: { requireWholeDeck?: boolean },
  ): Promise<CombinedGateResult | null>
  invalidateVerdicts(deckKey: string): Promise<void>
}

// ---------------------------------------------------------------------------
// Runtime directory & strict trust-boundary validation (P1-03)
// ---------------------------------------------------------------------------

export function defaultRuntimeDir(): string {
  if (process.env.POWERPOINT_MCP_RUNTIME_DIR) return resolve(process.env.POWERPOINT_MCP_RUNTIME_DIR)
  const xdg = process.env.XDG_RUNTIME_DIR
  if (xdg) return join(resolve(xdg), 'powerpoint-mcp')
  return join(homedir(), '.powerpoint-mcp', 'run')
}

export function defaultDaemonSocketPath(runtimeDir = defaultRuntimeDir()): string {
  return join(runtimeDir, 'bridge.sock')
}

function assertOwnerOnlyMode(pathLabel: string, mode: number): void {
  if (process.platform !== 'win32' && (mode & 0o077) !== 0) {
    throw new Error(
      `UNSAFE_RUNTIME_PERMS: "${pathLabel}" has permissions ${(mode & 0o777).toString(8)} (must be owner-only)`,
    )
  }
}

export function validateRuntimeDir(dir: string): string {
  const abs = resolve(dir)
  if (!existsSync(abs)) {
    throw new Error(`RUNTIME_DIR_MISSING: "${abs}" does not exist`)
  }
  const st = lstatSync(abs)
  if (st.isSymbolicLink() || !st.isDirectory()) {
    throw new Error(`UNSAFE_RUNTIME_DIR: "${abs}" must be a real directory (not a symlink or file)`)
  }
  if (typeof process.getuid === 'function' && st.uid !== process.getuid()) {
    throw new Error(`UNSAFE_RUNTIME_DIR: "${abs}" is owned by uid ${st.uid}, expected ${process.getuid()}`)
  }
  assertOwnerOnlyMode(abs, st.mode)
  return abs
}

export function ensureRuntimeDir(dir = defaultRuntimeDir()): string {
  const abs = resolve(dir)
  if (existsSync(abs)) {
    const pre = lstatSync(abs)
    if (pre.isSymbolicLink() || !pre.isDirectory()) {
      throw new Error(`UNSAFE_RUNTIME_DIR: "${abs}" is not a real directory`)
    }
    if (typeof process.getuid === 'function' && pre.uid !== process.getuid()) {
      throw new Error(`UNSAFE_RUNTIME_DIR: "${abs}" is owned by uid ${pre.uid}, expected ${process.getuid()}`)
    }
    if (process.platform !== 'win32') {
      chmodSync(abs, 0o700)
    }
    return validateRuntimeDir(abs)
  }

  mkdirSync(abs, { recursive: true, mode: 0o700 })
  if (process.platform !== 'win32') {
    chmodSync(abs, 0o700)
  }
  return validateRuntimeDir(abs)
}

export function validateSocketEndpoint(socketPath: string): void {
  const abs = resolve(socketPath)
  validateRuntimeDir(dirname(abs))
  if (!existsSync(abs)) {
    throw new Error(`SOCKET_NOT_FOUND: "${abs}" does not exist`)
  }
  const st = lstatSync(abs)
  if (st.isSymbolicLink() || !st.isSocket()) {
    throw new Error(`UNSAFE_SOCKET: "${abs}" is not a Unix domain socket`)
  }
  if (typeof process.getuid === 'function' && st.uid !== process.getuid()) {
    throw new Error(`UNSAFE_SOCKET: "${abs}" is owned by uid ${st.uid}, expected ${process.getuid()}`)
  }
  assertOwnerOnlyMode(abs, st.mode)
}

function isPidAlive(pid: number): boolean {
  if (!Number.isInteger(pid) || pid <= 0) return false
  try {
    process.kill(pid, 0)
    return true
  } catch (err) {
    const code = (err as NodeJS.ErrnoException).code
    // EPERM means the process exists but belongs to another user
    return code === 'EPERM'
  }
}

// ---------------------------------------------------------------------------
// Per-presentation FIFO lock + monotonic revision tracker
// ---------------------------------------------------------------------------

export class PresentationCoordinator {
  private locks = new Map<string, Promise<void>>()
  private revisions = new Map<string, number>()

  getRevision(presentationId: string): number {
    return this.revisions.get(presentationId) ?? 0
  }

  bumpRevision(presentationId: string): number {
    const next = this.getRevision(presentationId) + 1
    this.revisions.set(presentationId, next)
    return next
  }

  async withPresentationLock<T>(presentationId: string, fn: () => Promise<T>): Promise<T> {
    const prev = this.locks.get(presentationId) ?? Promise.resolve()
    const { promise: releasePromise, resolve: release } = Promise.withResolvers<void>()
    const tail = prev.then(() => releasePromise)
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
// Shared transaction executor (used by BOTH InProcessBridgeClient & Daemon IPC)
// ---------------------------------------------------------------------------

async function runPoolTransaction(
  pool: ConnectionPool,
  coordinator: PresentationCoordinator,
  req: TransactionRequest,
  verdictStore?: VerdictStore,
): Promise<TransactionResult> {
  const initialTarget = pool.resolveTarget(req.presentationId)
  const presId = initialTarget.presentationId
  return coordinator.withPresentationLock(presId, async () => {
    const currentRev = coordinator.getRevision(presId)
    if (req.expectedRevision !== undefined && currentRev !== req.expectedRevision) {
      throw new Error(
        `STALE_REVISION: Expected revision ${req.expectedRevision} for "${presId}", but current revision is ${currentRev}. Re-read before editing.`,
      )
    }
    const target = pool.resolveTarget(presId)
    try {
      const data = await pool.sendCommand(req.action, req.params, target.ws, req.timeoutMs)
      const revision = req.mutating ? coordinator.bumpRevision(presId) : coordinator.getRevision(presId)
      if (req.mutating) {
        verdictStore?.invalidate(`live:${presId}`)
      }
      return { data, presentationId: presId, revision }
    } catch (err) {
      // P1-11: If a mutating command fails with unknown outcome (or any non-never-started
      // post-dispatch error), host state may have partially mutated. Conservatively advance
      // revision and invalidate verdicts so stale expectedRevision cannot be reused.
      const definitelyNeverStarted = err instanceof CommandOutcomeError && err.outcome === 'never-started'
      if (req.mutating && !definitelyNeverStarted) {
        coordinator.bumpRevision(presId)
        verdictStore?.invalidate(`live:${presId}`)
      }
      throw err
    }
  })
}

// ---------------------------------------------------------------------------
// InProcessBridgeClient (wraps ConnectionPool directly for --http / tests)
// ---------------------------------------------------------------------------

export class InProcessBridgeClient implements BridgeClient {
  readonly mode = 'in-process' as const
  readonly coordinator: PresentationCoordinator
  readonly verdictStore: VerdictStore
  private pool: ConnectionPool
  private info?: DaemonInfo

  constructor(
    pool: ConnectionPool,
    info?: DaemonInfo,
    coordinator = new PresentationCoordinator(),
    verdictStore = new VerdictStore(),
  ) {
    this.pool = pool
    this.info = info
    this.coordinator = coordinator
    this.verdictStore = verdictStore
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
  ): Promise<{ data: unknown; presentationId: string; revision: number }> {
    return runPoolTransaction(this.pool, this.coordinator, {
      action,
      params,
      ...(presentationId ? { presentationId } : {}),
      mutating: false,
      ...(timeoutMs !== undefined ? { timeoutMs } : {}),
    })
  }

  async executeTransaction(req: TransactionRequest): Promise<TransactionResult> {
    return runPoolTransaction(this.pool, this.coordinator, req, this.verdictStore)
  }

  async getRevision(presentationId: string): Promise<number> {
    return this.coordinator.getRevision(presentationId)
  }

  async bumpRevision(presentationId: string): Promise<number> {
    return this.coordinator.withPresentationLock(presentationId, async () => {
      const rev = this.coordinator.bumpRevision(presentationId)
      this.verdictStore.invalidate(`live:${presentationId}`)
      return rev
    })
  }

  withPresentationLock<T>(presentationId: string, fn: () => Promise<T>): Promise<T> {
    return this.coordinator.withPresentationLock(presentationId, fn)
  }

  async getDaemonInfo(): Promise<DaemonInfo | null> {
    if (!this.info) return null
    return { ...this.info, connections: this.pool.size }
  }

  async issueReviewBundle(
    deckKey: string,
    deckRevision: string,
    opts?: IssueReviewBundleOptions,
  ): Promise<IssuedReviewBundle> {
    return this.verdictStore.issueReviewBundle(deckKey, deckRevision, opts)
  }

  async submitVisualVerdict(params: {
    deckKey: string
    currentRevision: string
    tier1Report: QualityReport
    input: VisualVerdictInput
    passThreshold?: number
  }): Promise<CombinedGateResult> {
    return this.verdictStore.evaluateAndRecord(
      params.deckKey,
      params.currentRevision,
      params.tier1Report,
      params.input,
      params.passThreshold,
    )
  }

  async getValidVerdict(
    deckKey: string,
    currentRevision: string,
    options?: { requireWholeDeck?: boolean },
  ): Promise<CombinedGateResult | null> {
    return this.verdictStore.getValidVerdict(deckKey, currentRevision, options)
  }

  async invalidateVerdicts(deckKey: string): Promise<void> {
    this.verdictStore.invalidate(deckKey)
  }
}

// ---------------------------------------------------------------------------
// Daemon IPC Protocol (newline-delimited JSON over 0600 Unix domain socket)
// ---------------------------------------------------------------------------

const IpcErrorEnvelopeSchema = z.object({
  message: z.string(),
  name: z.string().optional(),
  code: z.string().optional(),
  outcome: z.enum(['never-started', 'unknown']).optional(),
})
type IpcErrorEnvelope = z.infer<typeof IpcErrorEnvelopeSchema>

const IpcRequestSchema = z.object({
  id: z.string().min(1),
  protocolVersion: z.number().int(),
  clientVersion: z.string().min(1),
  method: z.enum([
    'ping',
    'listPresentations',
    'sendCommand',
    'executeTransaction',
    'getRevision',
    'bumpRevision',
    'issueReviewBundle',
    'submitVisualVerdict',
    'getValidVerdict',
    'invalidateVerdicts',
    'shutdown',
  ]),
  params: z.record(z.string(), z.unknown()).optional(),
})
type IpcRequest = z.infer<typeof IpcRequestSchema>

interface IpcResponse {
  id: string
  ok: boolean
  result?: unknown
  error?: IpcErrorEnvelope
}

function serializeIpcError(err: unknown): IpcErrorEnvelope {
  if (err instanceof CommandOutcomeError) {
    return {
      message: err.message,
      name: 'CommandOutcomeError',
      outcome: err.outcome,
    }
  }
  if (err instanceof Error) {
    const code = (err as NodeJS.ErrnoException).code
    return {
      message: err.message,
      name: err.name,
      ...(typeof code === 'string' ? { code } : {}),
    }
  }
  return { message: String(err) }
}

function deserializeIpcError(envelope: IpcErrorEnvelope): Error {
  if (envelope.name === 'CommandOutcomeError' && envelope.outcome) {
    return new CommandOutcomeError(envelope.outcome, envelope.message)
  }
  const err = new Error(envelope.message)
  if (envelope.name) err.name = envelope.name
  if (envelope.code) (err as NodeJS.ErrnoException).code = envelope.code
  return err
}

export interface DaemonIpcHandle {
  socketPath: string
  server: Server
  close(): Promise<void>
}

function safeWriteSocket(socket: Socket, payload: IpcResponse): void {
  if (socket.destroyed || !socket.writable) return
  try {
    socket.write(`${JSON.stringify(payload)}\n`)
  } catch {
    // Client disconnected mid-write — ignore cleanly
  }
}

export async function startDaemonIpcServer(options: {
  pool: ConnectionPool
  coordinator?: PresentationCoordinator
  verdictStore?: VerdictStore
  socketPath?: string
  serverVersion: string
  bridgePort: number
  bridgeTls: boolean
  onShutdownRequested?: () => void
}): Promise<DaemonIpcHandle> {
  const socketPath = resolve(options.socketPath ?? defaultDaemonSocketPath())
  ensureRuntimeDir(dirname(socketPath))

  // Remove stale socket if unreachable (refuse symlinks or live endpoints)
  if (existsSync(socketPath)) {
    const st = lstatSync(socketPath)
    if (st.isSymbolicLink() || !st.isSocket()) {
      throw new Error(`UNSAFE_SOCKET: Refusing to replace non-socket at "${socketPath}"`)
    }
    const alive = await probeDaemon(socketPath, 500)
    if (alive) {
      throw new Error(`DAEMON_ALREADY_RUNNING: Daemon already active at ${socketPath} (pid=${alive.pid})`)
    }
    rmSync(socketPath, { force: true })
  }

  const coordinator = options.coordinator ?? new PresentationCoordinator()
  const verdictStore = options.verdictStore ?? new VerdictStore()
  const activeSockets = new Set<Socket>()
  const server = createServer((socket: Socket) => {
    activeSockets.add(socket)
    socket.once('close', () => {
      activeSockets.delete(socket)
    })
    socket.on('error', () => {
      // Never let a single client transport reset terminate the shared daemon
    })

    const decoder = new StringDecoder('utf8')
    let buf = ''
    let bufferedBytes = 0

    socket.on('data', (chunk: Buffer) => {
      bufferedBytes += chunk.byteLength
      if (bufferedBytes > MAX_IPC_LINE_BYTES) {
        safeWriteSocket(socket, {
          id: 'frame-error',
          ok: false,
          error: { message: `IPC frame exceeded maximum size (${MAX_IPC_LINE_BYTES} bytes)`, code: 'FRAME_TOO_LARGE' },
        })
        socket.destroy()
        return
      }
      buf += decoder.write(chunk)
      let newlineIdx = buf.indexOf('\n')
      while (newlineIdx !== -1) {
        const line = buf.slice(0, newlineIdx).trim()
        buf = buf.slice(newlineIdx + 1)
        bufferedBytes = Buffer.byteLength(buf, 'utf8')
        newlineIdx = buf.indexOf('\n')
        if (!line) continue

        let rawParsed: unknown
        try {
          rawParsed = JSON.parse(line)
        } catch {
          safeWriteSocket(socket, {
            id: 'parse-error',
            ok: false,
            error: { message: 'Malformed IPC JSON frame', code: 'MALFORMED_JSON' },
          })
          continue
        }

        const validated = IpcRequestSchema.safeParse(rawParsed)
        if (!validated.success) {
          const fallbackId =
            rawParsed && typeof rawParsed === 'object' && typeof (rawParsed as { id?: unknown }).id === 'string'
              ? (rawParsed as { id: string }).id
              : 'invalid-request'
          safeWriteSocket(socket, {
            id: fallbackId,
            ok: false,
            error: {
              message: `INVALID_IPC_REQUEST: ${validated.error.issues.map((i) => i.message).join('; ')}`,
              code: 'INVALID_IPC_REQUEST',
            },
          })
          continue
        }

        const req = validated.data
        void handleIpcRequest(req, options, coordinator, verdictStore)
          .then((result) => {
            safeWriteSocket(socket, { id: req.id, ok: true, result })
          })
          .catch((err: unknown) => {
            safeWriteSocket(socket, {
              id: req.id,
              ok: false,
              error: serializeIpcError(err),
            })
          })
      }
    })
  })

  await new Promise<void>((resolveListen, rejectListen) => {
    server.once('error', rejectListen)
    server.listen(socketPath, () => {
      server.removeListener('error', rejectListen)
      try {
        if (process.platform !== 'win32') {
          chmodSync(socketPath, 0o600)
        }
        validateSocketEndpoint(socketPath)
      } catch (err) {
        server.close()
        rmSync(socketPath, { force: true })
        rejectListen(err)
        return
      }
      resolveListen()
    })
  })

  // Record exact (dev, ino) of OUR socket so close() only removes our own endpoint
  const ownStat = lstatSync(socketPath)

  return {
    socketPath,
    server,
    async close() {
      // P2-13: Stop accepting new connections and immediately tear down active IPC sockets
      // so server.close() completes deterministically without hanging on idle clients.
      const closePromise = new Promise<void>((resolveClose) => server.close(() => resolveClose()))
      for (const s of activeSockets) {
        try {
          s.destroy()
        } catch {}
      }
      activeSockets.clear()
      await closePromise
      try {
        const cur = lstatSync(socketPath)
        if (cur.dev === ownStat.dev && cur.ino === ownStat.ino) {
          rmSync(socketPath, { force: true })
        }
      } catch {
        // Already removed
      }
    },
  }
}

async function handleIpcRequest(
  req: IpcRequest,
  options: {
    pool: ConnectionPool
    serverVersion: string
    bridgePort: number
    bridgeTls: boolean
    socketPath?: string
    onShutdownRequested?: () => void
  },
  coordinator: PresentationCoordinator,
  verdictStore: VerdictStore,
): Promise<unknown> {
  if (req.protocolVersion !== DAEMON_PROTOCOL_VERSION) {
    throw new Error(
      `PROTOCOL_MISMATCH: Client protocol v${req.protocolVersion} != daemon protocol v${DAEMON_PROTOCOL_VERSION}. Restart the daemon with --daemon-stop.`,
    )
  }

  const params = req.params ?? {}
  if (req.method === 'ping') {
    const info: DaemonInfo = {
      protocolVersion: DAEMON_PROTOCOL_VERSION,
      serverVersion: options.serverVersion,
      pid: process.pid,
      bridgePort: options.bridgePort,
      bridgeTls: options.bridgeTls,
      socketPath: resolve(options.socketPath ?? defaultDaemonSocketPath()),
      connections: options.pool.size,
    }
    return info
  }

  if (req.method === 'listPresentations') {
    const out: PresentationSummary[] = []
    for (const [id, conn] of options.pool.entries()) {
      const liveness = options.pool.getLiveness(id, 60_000)
      out.push({
        presentationId: id,
        filePath: conn.filePath,
        ready: conn.ready,
        revision: coordinator.getRevision(id),
        lastSeenAt: liveness.lastSeenAt,
        alive: liveness.alive,
      })
    }
    return out
  }

  if (req.method === 'sendCommand') {
    const action = String(params.action ?? '')
    if (!action) throw new Error('INVALID_IPC_REQUEST: sendCommand requires action')
    const cmdParams = (params.params ?? {}) as Record<string, unknown>
    const presentationId = typeof params.presentationId === 'string' ? params.presentationId : undefined
    const timeoutMs = typeof params.timeoutMs === 'number' ? params.timeoutMs : undefined
    return runPoolTransaction(options.pool, coordinator, {
      action,
      params: cmdParams,
      ...(presentationId ? { presentationId } : {}),
      mutating: false,
      ...(timeoutMs !== undefined ? { timeoutMs } : {}),
    })
  }

  if (req.method === 'executeTransaction') {
    const action = String(params.action ?? '')
    if (!action) throw new Error('INVALID_IPC_REQUEST: executeTransaction requires action')
    const txReq: TransactionRequest = {
      action,
      params: (params.params ?? {}) as Record<string, unknown>,
      ...(typeof params.presentationId === 'string' ? { presentationId: params.presentationId } : {}),
      ...(typeof params.expectedRevision === 'number' ? { expectedRevision: params.expectedRevision } : {}),
      mutating: params.mutating !== false,
      ...(typeof params.timeoutMs === 'number' ? { timeoutMs: params.timeoutMs } : {}),
    }
    return runPoolTransaction(options.pool, coordinator, txReq, verdictStore)
  }

  if (req.method === 'getRevision') {
    const presentationId = String(params.presentationId ?? '')
    return { revision: coordinator.getRevision(presentationId) }
  }

  if (req.method === 'bumpRevision') {
    const presentationId = String(params.presentationId ?? '')
    const revision = await coordinator.withPresentationLock(presentationId, async () => {
      const next = coordinator.bumpRevision(presentationId)
      verdictStore.invalidate(`live:${presentationId}`)
      return next
    })
    return { revision }
  }

  if (req.method === 'issueReviewBundle') {
    const deckKey = String(params.deckKey ?? '')
    const deckRevision = String(params.deckRevision ?? '')
    if (!deckKey || !deckRevision) {
      throw new Error('INVALID_IPC_REQUEST: issueReviewBundle requires deckKey and deckRevision')
    }
    const opts = (params.opts ?? {}) as IssueReviewBundleOptions
    return verdictStore.issueReviewBundle(deckKey, deckRevision, opts)
  }

  if (req.method === 'submitVisualVerdict') {
    const deckKey = String(params.deckKey ?? '')
    const currentRevision = String(params.currentRevision ?? '')
    const tier1Report = params.tier1Report as QualityReport
    const input = params.input as VisualVerdictInput
    const passThreshold = typeof params.passThreshold === 'number' ? params.passThreshold : undefined
    return verdictStore.evaluateAndRecord(deckKey, currentRevision, tier1Report, input, passThreshold)
  }

  if (req.method === 'getValidVerdict') {
    const deckKey = String(params.deckKey ?? '')
    const currentRevision = String(params.currentRevision ?? '')
    const opts = (params.options ?? undefined) as { requireWholeDeck?: boolean } | undefined
    return verdictStore.getValidVerdict(deckKey, currentRevision, opts)
  }

  if (req.method === 'invalidateVerdicts') {
    const deckKey = String(params.deckKey ?? '')
    if (deckKey) verdictStore.invalidate(deckKey)
    return { ok: true }
  }

  if (req.method === 'shutdown') {
    if (options.onShutdownRequested) {
      setImmediate(options.onShutdownRequested)
    }
    return { stopping: true }
  }

  throw new Error(`Unknown IPC method: ${String(req.method)}`)
}

// ---------------------------------------------------------------------------
// Low-level IPC RPC caller (with strict endpoint validation & CommandOutcomeError)
// ---------------------------------------------------------------------------

export async function callDaemonIpc(
  socketPath: string,
  method: IpcRequest['method'],
  params?: Record<string, unknown>,
  options?: { timeoutMs?: number; protocolVersion?: number; clientVersion?: string; mutating?: boolean },
): Promise<unknown> {
  const absSocket = resolve(socketPath)
  validateSocketEndpoint(absSocket)

  const timeoutMs = options?.timeoutMs ?? 30_000
  const protocolVersion = options?.protocolVersion ?? DAEMON_PROTOCOL_VERSION
  const clientVersion = options?.clientVersion ?? '0.6.0'
  const isMutating = options?.mutating === true

  return new Promise<unknown>((resolvePromise, rejectPromise) => {
    const id = randomUUID()
    const socket = createConnection(absSocket)
    let settled = false
    let dispatched = false
    const decoder = new StringDecoder('utf8')
    let buf = ''

    const finish = (err: Error | null, value?: unknown) => {
      if (settled) return
      settled = true
      clearTimeout(timer)
      socket.destroy()
      if (err) rejectPromise(err)
      else resolvePromise(value)
    }

    const transportFailure = (reason: string): Error => {
      if (isMutating && dispatched) {
        return new CommandOutcomeError('unknown', `IPC transport failed after mutating dispatch: ${reason}`)
      }
      return new CommandOutcomeError('never-started', `IPC transport failed: ${reason}`)
    }

    const timer = setTimeout(() => {
      finish(transportFailure(`Daemon IPC timeout after ${timeoutMs}ms (${method})`))
    }, timeoutMs)

    socket.once('error', (err) => finish(transportFailure(err.message)))
    socket.once('close', () => {
      if (!settled) finish(transportFailure('Daemon closed IPC socket unexpectedly'))
    })

    socket.once('connect', () => {
      const req: IpcRequest = {
        id,
        protocolVersion,
        clientVersion,
        method,
        ...(params ? { params } : {}),
      }
      dispatched = true
      socket.write(`${JSON.stringify(req)}\n`)
    })

    socket.on('data', (chunk: Buffer) => {
      buf += decoder.write(chunk)
      const nl = buf.indexOf('\n')
      if (nl === -1) return
      const line = buf.slice(0, nl).trim()
      try {
        const res = JSON.parse(line) as IpcResponse
        if (res.ok) {
          finish(null, res.result)
        } else {
          const parsedErr = IpcErrorEnvelopeSchema.safeParse(res.error)
          finish(
            parsedErr.success
              ? deserializeIpcError(parsedErr.data)
              : new Error(typeof res.error === 'string' ? res.error : 'Daemon IPC error'),
          )
        }
      } catch (err) {
        finish(err instanceof Error ? err : new Error(String(err)))
      }
    })
  })
}

export async function probeDaemon(
  socketPath = defaultDaemonSocketPath(),
  timeoutMs = 1_000,
): Promise<DaemonInfo | null> {
  if (!existsSync(socketPath)) return null
  try {
    validateSocketEndpoint(socketPath)
    const res = (await callDaemonIpc(socketPath, 'ping', undefined, { timeoutMs })) as DaemonInfo
    return res
  } catch {
    return null
  }
}

export async function stopDaemon(socketPath = defaultDaemonSocketPath()): Promise<boolean> {
  if (!existsSync(socketPath)) return false
  try {
    await callDaemonIpc(socketPath, 'shutdown', undefined, { timeoutMs: 2_000 })
    return true
  } catch {
    return false
  }
}

// ---------------------------------------------------------------------------
// Atomic single-winner daemon auto-spawn (O_CREAT | O_EXCL lockfile + PID check)
// ---------------------------------------------------------------------------

interface StartupLockPayload {
  pid: number
  phase: 'pre-spawn' | 'spawning' | 'spawned'
  childPid?: number
  nonce: string
  createdAt: number
}

function atomicUpdateStartupLock(lockPath: string, payload: StartupLockPayload): void {
  const tmpPath = `${lockPath}.${process.pid}.${randomUUID().slice(0, 8)}.tmp`
  const fd = openSync(tmpPath, constants.O_CREAT | constants.O_EXCL | constants.O_WRONLY, 0o600)
  try {
    writeSync(fd, JSON.stringify(payload))
  } catch (err) {
    try {
      rmSync(tmpPath, { force: true })
    } catch {}
    throw err
  } finally {
    closeSync(fd)
  }
  try {
    renameSync(tmpPath, lockPath)
  } catch (err) {
    try {
      rmSync(tmpPath, { force: true })
    } catch {}
    throw err
  }
}

function tryAcquireStartupLock(lockPath: string): { acquired: boolean; nonce?: string } {
  const nonce = randomUUID()
  const payload: StartupLockPayload = { pid: process.pid, phase: 'pre-spawn', nonce, createdAt: Date.now() }
  const attemptOpen = (): boolean => {
    try {
      const fd = openSync(lockPath, constants.O_CREAT | constants.O_EXCL | constants.O_WRONLY, 0o600)
      try {
        writeSync(fd, JSON.stringify(payload))
      } finally {
        closeSync(fd)
      }
      return true
    } catch (err) {
      if ((err as NodeJS.ErrnoException).code === 'EEXIST') return false
      throw err
    }
  }

  if (attemptOpen()) return { acquired: true, nonce }

  // Inspect existing lock:
  // - phase === 'pre-spawn': no child was spawned yet; safe to reclaim once starter PID is dead.
  // - phase === 'spawned': safe to reclaim only once BOTH starter PID and childPid are dead.
  // - phase === 'spawning' (or unparseable): child may exist with unrecorded PID; NEVER auto-reclaim.
  try {
    const st = lstatSync(lockPath)
    if (st.isSymbolicLink() || !st.isFile()) {
      throw new Error(`UNSAFE_LOCKFILE: "${lockPath}" is not a regular file`)
    }
    const raw = readFileSync(lockPath, 'utf8')
    let parsed: Partial<StartupLockPayload> | null = null
    try {
      parsed = JSON.parse(raw) as Partial<StartupLockPayload>
    } catch {
      parsed = null
    }
    if (!parsed || typeof parsed.pid !== 'number') {
      return { acquired: false }
    }
    if (parsed.phase === 'spawning') {
      // Child may have been spawned without recording childPid — preserve exclusivity
      return { acquired: false }
    }
    const ageMs = Date.now() - st.mtimeMs
    const starterAlive = isPidAlive(parsed.pid)
    if (parsed.phase === 'pre-spawn') {
      if (!starterAlive && ageMs > 500) {
        rmSync(lockPath, { force: true })
        if (attemptOpen()) return { acquired: true, nonce }
      }
      return { acquired: false }
    }
    if (parsed.phase === 'spawned' && typeof parsed.childPid === 'number' && parsed.childPid > 0) {
      const childAlive = isPidAlive(parsed.childPid)
      if (!starterAlive && !childAlive && ageMs > 500) {
        rmSync(lockPath, { force: true })
        if (attemptOpen()) return { acquired: true, nonce }
      }
    }
  } catch {
    // Another waiter may have raced us — fall through as waiter
  }
  return { acquired: false }
}

function releaseOwnStartupLock(lockPath: string, nonce: string): void {
  try {
    const raw = readFileSync(lockPath, 'utf8')
    const parsed = JSON.parse(raw) as Partial<StartupLockPayload>
    if (parsed.nonce === nonce) {
      rmSync(lockPath, { force: true })
    }
  } catch {
    // Already removed
  }
}

export async function ensureDaemonRunning(options: {
  runtimeDir?: string
  spawnCommand: string
  spawnArgs: string[]
  env?: NodeJS.ProcessEnv
  waitTimeoutMs?: number
}): Promise<DaemonInfo> {
  const runtimeDir = ensureRuntimeDir(options.runtimeDir ?? defaultRuntimeDir())
  const socketPath = defaultDaemonSocketPath(runtimeDir)
  const waitTimeoutMs = options.waitTimeoutMs ?? 8_000

  const existing = await probeDaemon(socketPath, 500)
  if (existing) return existing

  const lockPath = join(runtimeDir, 'daemon.lock')
  const lock = tryAcquireStartupLock(lockPath)

  if (lock.acquired && lock.nonce) {
    let spawnError: Error | null = null
    let releaseLock = true
    try {
      // Double-check after winning the lock in case another winner just finished
      const raced = await probeDaemon(socketPath, 500)
      if (raced) return raced

      // Clean up dead socket atomically while holding the exclusive startup lock
      if (existsSync(socketPath)) {
        const st = lstatSync(socketPath)
        if (!st.isSymbolicLink() && st.isSocket()) {
          rmSync(socketPath, { force: true })
        }
      }

      // Transition lock atomically to 'spawning' BEFORE spawning so if a subsequent
      // post-spawn lock update fails and the child survives, no competing starter can
      // auto-reclaim the lock even after this starter exits.
      atomicUpdateStartupLock(lockPath, {
        pid: process.pid,
        phase: 'spawning',
        nonce: lock.nonce,
        createdAt: Date.now(),
      })

      const child = spawn(options.spawnCommand, options.spawnArgs, {
        detached: true,
        stdio: 'ignore',
        env: { ...process.env, ...options.env, POWERPOINT_MCP_RUNTIME_DIR: runtimeDir },
      })
      let childExited = false
      child.once('exit', () => {
        childExited = true
      })
      child.once('error', (err) => {
        spawnError = err
      })
      child.unref()

      const isChildStillAlive = (): boolean =>
        !childExited && typeof child.pid === 'number' && child.pid > 0 && isPidAlive(child.pid)

      // Atomically record childPid in the startup lock immediately after spawn
      if (typeof child.pid === 'number' && child.pid > 0) {
        try {
          atomicUpdateStartupLock(lockPath, {
            pid: process.pid,
            phase: 'spawned',
            childPid: child.pid,
            nonce: lock.nonce,
            createdAt: Date.now(),
          })
        } catch (lockErr) {
          // Kill child and confirm termination; if it survives, retain the 'spawning' lock
          // permanently so exclusivity holds even after this starter exits.
          try {
            process.kill(child.pid, 'SIGKILL')
          } catch {}
          const killDeadline = Date.now() + 1_500
          while (Date.now() < killDeadline && isChildStillAlive()) {
            await new Promise((r) => setTimeout(r, 50))
          }
          if (isChildStillAlive()) {
            releaseLock = false
          }
          throw lockErr
        }
      }

      const deadline = Date.now() + waitTimeoutMs
      while (Date.now() < deadline) {
        if (spawnError) throw spawnError
        const info = await probeDaemon(socketPath, 300)
        if (info) return info
        await new Promise((r) => setTimeout(r, 100))
      }
      // Terminate slow-starting child and wait for confirmed exit before releasing the
      // startup lock so a second starter cannot race a belatedly booting daemon.
      if (typeof child.pid === 'number' && child.pid > 0) {
        try {
          process.kill(child.pid, 'SIGTERM')
        } catch {
          // Process already exited
        }
        const termDeadline = Date.now() + 1_500
        while (Date.now() < termDeadline && isChildStillAlive()) {
          await new Promise((r) => setTimeout(r, 50))
        }
        if (isChildStillAlive()) {
          try {
            process.kill(child.pid, 'SIGKILL')
          } catch {
            // Process already exited
          }
          const killDeadline = Date.now() + 1_500
          while (Date.now() < killDeadline && isChildStillAlive()) {
            await new Promise((r) => setTimeout(r, 50))
          }
        }
        if (isChildStillAlive()) {
          // Child is still alive after SIGKILL; retain startup lock (which holds childPid
          // atomically under phase: 'spawned') so subsequent starters cannot race it.
          releaseLock = false
          throw new Error(
            `DAEMON_START_TIMEOUT: Bridge daemon child pid ${child.pid} remained alive after SIGKILL; startup lock retained`,
          )
        }
      }
      throw new Error(
        `DAEMON_START_TIMEOUT: Bridge daemon did not become ready at ${socketPath} within ${waitTimeoutMs}ms`,
      )
    } finally {
      if (releaseLock) {
        releaseOwnStartupLock(lockPath, lock.nonce)
      }
    }
  }

  // Wait for the winner holding the lock to finish booting the daemon
  const deadline = Date.now() + waitTimeoutMs
  while (Date.now() < deadline) {
    const info = await probeDaemon(socketPath, 300)
    if (info) return info
    await new Promise((r) => setTimeout(r, 100))
  }
  throw new Error(
    `DAEMON_START_TIMEOUT: Shared bridge daemon did not become ready at ${socketPath} within ${waitTimeoutMs}ms`,
  )
}

// ---------------------------------------------------------------------------
// DaemonBridgeClient (thin MCP session client talking to shared daemon via IPC)
// ---------------------------------------------------------------------------

export class DaemonBridgeClient implements BridgeClient {
  readonly mode = 'daemon' as const
  private socketPath: string
  private clientVersion: string
  private localFallbackCoordinator = new PresentationCoordinator()
  private offlineFallbackVerdictStore = new VerdictStore()

  constructor(socketPath = defaultDaemonSocketPath(), clientVersion = '0.6.0') {
    this.socketPath = resolve(socketPath)
    this.clientVersion = clientVersion
  }

  async listPresentations(): Promise<PresentationSummary[]> {
    return (await callDaemonIpc(this.socketPath, 'listPresentations', undefined, {
      clientVersion: this.clientVersion,
    })) as PresentationSummary[]
  }

  async sendCommand(
    action: string,
    params: Record<string, unknown>,
    presentationId?: string,
    timeoutMs?: number,
  ): Promise<{ data: unknown; presentationId: string; revision: number }> {
    return (await callDaemonIpc(
      this.socketPath,
      'sendCommand',
      {
        action,
        params,
        ...(presentationId ? { presentationId } : {}),
        ...(timeoutMs ? { timeoutMs } : {}),
      },
      { timeoutMs: (timeoutMs ?? 30_000) + 5_000, clientVersion: this.clientVersion },
    )) as { data: unknown; presentationId: string; revision: number }
  }

  async executeTransaction(req: TransactionRequest): Promise<TransactionResult> {
    return (await callDaemonIpc(
      this.socketPath,
      'executeTransaction',
      {
        action: req.action,
        params: req.params,
        ...(req.presentationId ? { presentationId: req.presentationId } : {}),
        ...(req.expectedRevision !== undefined ? { expectedRevision: req.expectedRevision } : {}),
        mutating: req.mutating !== false,
        ...(req.timeoutMs ? { timeoutMs: req.timeoutMs } : {}),
      },
      {
        timeoutMs: (req.timeoutMs ?? 30_000) + 5_000,
        clientVersion: this.clientVersion,
        mutating: req.mutating !== false,
      },
    )) as TransactionResult
  }

  async getRevision(presentationId: string): Promise<number> {
    const res = (await callDaemonIpc(
      this.socketPath,
      'getRevision',
      { presentationId },
      { clientVersion: this.clientVersion },
    )) as { revision: number }
    return res.revision
  }

  async bumpRevision(presentationId: string): Promise<number> {
    const res = (await callDaemonIpc(
      this.socketPath,
      'bumpRevision',
      { presentationId },
      { clientVersion: this.clientVersion, mutating: true },
    )) as { revision: number }
    return res.revision
  }

  withPresentationLock<T>(presentationId: string, fn: () => Promise<T>): Promise<T> {
    // Note: cross-client mutation locking is enforced daemon-side via executeTransaction().
    return this.localFallbackCoordinator.withPresentationLock(presentationId, fn)
  }

  async getDaemonInfo(): Promise<DaemonInfo | null> {
    return probeDaemon(this.socketPath, 1_000)
  }

  private canFallbackOfflineVerdict(deckKey: string, err: unknown): boolean {
    if (!deckKey.startsWith('file:')) return false
    const msg = err instanceof Error ? err.message : String(err)
    return msg.includes('SOCKET_NOT_FOUND') || msg.includes('RUNTIME_DIR_MISSING')
  }

  async issueReviewBundle(
    deckKey: string,
    deckRevision: string,
    opts?: IssueReviewBundleOptions,
  ): Promise<IssuedReviewBundle> {
    try {
      return (await callDaemonIpc(
        this.socketPath,
        'issueReviewBundle',
        { deckKey, deckRevision, ...(opts ? { opts } : {}) },
        { clientVersion: this.clientVersion },
      )) as IssuedReviewBundle
    } catch (err) {
      if (this.canFallbackOfflineVerdict(deckKey, err)) {
        return this.offlineFallbackVerdictStore.issueReviewBundle(deckKey, deckRevision, opts)
      }
      throw err
    }
  }

  async submitVisualVerdict(params: {
    deckKey: string
    currentRevision: string
    tier1Report: QualityReport
    input: VisualVerdictInput
    passThreshold?: number
  }): Promise<CombinedGateResult> {
    try {
      return (await callDaemonIpc(
        this.socketPath,
        'submitVisualVerdict',
        {
          deckKey: params.deckKey,
          currentRevision: params.currentRevision,
          tier1Report: params.tier1Report,
          input: params.input,
          ...(params.passThreshold !== undefined ? { passThreshold: params.passThreshold } : {}),
        },
        { clientVersion: this.clientVersion },
      )) as CombinedGateResult
    } catch (err) {
      if (this.canFallbackOfflineVerdict(params.deckKey, err)) {
        return this.offlineFallbackVerdictStore.evaluateAndRecord(
          params.deckKey,
          params.currentRevision,
          params.tier1Report,
          params.input,
          params.passThreshold,
        )
      }
      throw err
    }
  }

  async getValidVerdict(
    deckKey: string,
    currentRevision: string,
    options?: { requireWholeDeck?: boolean },
  ): Promise<CombinedGateResult | null> {
    try {
      return (await callDaemonIpc(
        this.socketPath,
        'getValidVerdict',
        { deckKey, currentRevision, ...(options ? { options } : {}) },
        { clientVersion: this.clientVersion },
      )) as CombinedGateResult | null
    } catch (err) {
      if (this.canFallbackOfflineVerdict(deckKey, err)) {
        return this.offlineFallbackVerdictStore.getValidVerdict(deckKey, currentRevision, options)
      }
      throw err
    }
  }

  async invalidateVerdicts(deckKey: string): Promise<void> {
    try {
      await callDaemonIpc(this.socketPath, 'invalidateVerdicts', { deckKey }, { clientVersion: this.clientVersion })
    } catch (err) {
      if (this.canFallbackOfflineVerdict(deckKey, err)) {
        this.offlineFallbackVerdictStore.invalidate(deckKey)
        return
      }
      throw err
    }
  }
}

// ---------------------------------------------------------------------------
// 5-Layer Diagnostics (`deck_status`) — ALWAYS emits all 5 layers (P2-15)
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
  let queryFailed = false
  if (daemonHealthy) {
    try {
      presentations = await options.bridge.listPresentations()
    } catch (err) {
      queryFailed = true
      layers.push({
        layer: 'addin',
        status: 'error',
        detail: `Failed to query bridge connections: ${err instanceof Error ? err.message : String(err)}`,
        fix: 'Restart the bridge daemon with `--daemon-stop` and retry.',
      })
      layers.push({
        layer: 'powerpoint',
        status: 'error',
        detail: 'Skipped — could not query add-in connections.',
      })
      layers.push({
        layer: 'deck',
        status: 'error',
        detail: 'No live presentations reachable.',
      })
    }
  }

  let capabilities: Record<string, boolean> | undefined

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
  } else if (!queryFailed && presentations.length === 0) {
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
  } else if (!queryFailed) {
    const alivePresentations = presentations.filter((p) => p.alive && p.ready)
    layers.push({
      layer: 'addin',
      status: alivePresentations.length > 0 ? 'ok' : 'error',
      detail: `${presentations.length} add-in connection(s) (${alivePresentations.length} alive and ready)`,
      ...(alivePresentations.length === 0
        ? { fix: 'Reload the PowerPoint MCP taskpane add-in; existing connection appears stale.' }
        : {}),
    })

    // Layer 4: PowerPoint host & capabilities
    const probeTarget = alivePresentations[0]
    if (options.probeCapabilities !== false && probeTarget) {
      try {
        const res = await options.bridge.sendCommand('getCapabilities', {}, probeTarget.presentationId, 5_000)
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
        layers.push({
          layer: 'powerpoint',
          status: 'warn',
          detail: 'Connected add-in did not answer getCapabilities (legacy add-in or standalone browser mode).',
        })
      }
    } else if (!probeTarget) {
      layers.push({
        layer: 'powerpoint',
        status: 'error',
        detail: 'No alive add-in connection available to probe Office.js host.',
      })
    } else {
      layers.push({
        layer: 'powerpoint',
        status: 'ok',
        detail: 'Capability probe skipped.',
      })
    }

    // Layer 5: Deck (based on actual alive & ready presentations!)
    layers.push({
      layer: 'deck',
      status: alivePresentations.length > 0 ? 'ok' : 'error',
      detail:
        alivePresentations.length > 0
          ? `${alivePresentations.length} presentation(s) ready: ${alivePresentations.map((p) => p.presentationId).join(', ')}`
          : `0 alive presentations ready (${presentations.length} stale connection(s))`,
    })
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
    ...(capabilities ? { capabilities } : {}),
    ...(firstFix ? { nextAction: firstFix } : {}),
  }
}
