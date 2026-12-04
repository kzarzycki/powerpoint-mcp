import { randomUUID } from 'node:crypto'
import { existsSync, mkdirSync, readFileSync, writeFileSync } from 'node:fs'
import type { IncomingMessage, ServerResponse } from 'node:http'
import { createServer as createHttpServer } from 'node:http'
import { createServer as createHttpsServer } from 'node:https'
import { homedir } from 'node:os'
import { dirname, extname, join, relative, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js'
import { StdioServerTransport } from '@modelcontextprotocol/sdk/server/stdio.js'
import { StreamableHTTPServerTransport } from '@modelcontextprotocol/sdk/server/streamableHttp.js'
import { isInitializeRequest } from '@modelcontextprotocol/sdk/types.js'
import type { WebSocket } from 'ws'
import { WebSocketServer } from 'ws'

import { ConnectionPool } from './bridge.ts'
import { substituteManifestPort } from './manifest.ts'
import { clearSessionWarnings, registerTools } from './tools.ts'
import {
  type BridgeClient,
  DaemonBridgeClient,
  defaultDaemonSocketPath,
  ensureDaemonRunning,
  InProcessBridgeClient,
  PresentationCoordinator,
  probeDaemon,
  startDaemonIpcServer,
  stopDaemon,
} from './v2/daemon.ts'
import { VerdictStore } from './v2/quality-engine.ts'
import { registerV2Tools } from './v2/tools.ts'
import { runVersionCheck } from './version-check.ts'

// ---------------------------------------------------------------------------
// Constants
// ---------------------------------------------------------------------------

const BRIDGE_DEFAULT_HTTP_PORT = 8080
const BRIDGE_DEFAULT_HTTPS_PORT = 8443
const MCP_HTTP_PORT = Number(process.env.MCP_PORT) || 3001
const MAX_HTTP_BODY_BYTES = 16 * 1024 * 1024 // 16 MiB — see README "HTTP body limit" for the sizing rationale
const SCRIPT_DIR = typeof __dirname !== 'undefined' ? __dirname : dirname(fileURLToPath(import.meta.url))
const PROJECT_ROOT = resolve(SCRIPT_DIR, '..')
const BRIDGE_CERT_PATH = resolve(PROJECT_ROOT, 'certs', 'localhost.pem')
const BRIDGE_KEY_PATH = resolve(PROJECT_ROOT, 'certs', 'localhost-key.pem')
const ADDIN_STATIC_DIR = resolve(PROJECT_ROOT, 'addin')

// Single source of truth for the running version (package.json), reused by the
// MCP server handshake and the update check.
const PKG_VERSION: string = (() => {
  try {
    return JSON.parse(readFileSync(resolve(PROJECT_ROOT, 'package.json'), 'utf8')).version
  } catch {
    return '0.0.0'
  }
})()

// ---------------------------------------------------------------------------
// Flag parsing
// ---------------------------------------------------------------------------

const cliArgs = process.argv.slice(2)
const enableStdio = cliArgs.includes('--stdio')
const enableHttp = cliArgs.includes('--http')
const enableBridge = cliArgs.includes('--bridge')
const enableDaemon = cliArgs.includes('--daemon')
const enableDaemonStatus = cliArgs.includes('--daemon-status')
const enableDaemonStop = cliArgs.includes('--daemon-stop')
const enableInProcess = cliArgs.includes('--in-process')
const useLegacyTools = cliArgs.includes('--legacy-tools') || process.env.POWERPOINT_MCP_LEGACY_TOOLS === '1'

const daemonControlMode = enableDaemonStatus || enableDaemonStop

// Default: --stdio if no transport/daemon flags given
const noFlagsGiven = !enableStdio && !enableHttp && !enableBridge && !enableDaemon && !daemonControlMode
const stdioActive = !daemonControlMode && !enableDaemon && (enableStdio || noFlagsGiven)
const httpActive = !daemonControlMode && !enableDaemon && enableHttp
// Use shared detached daemon for pure STDIO + --bridge runs (unless --in-process or --legacy-tools)
const useSharedDaemonClient = stdioActive && !httpActive && !enableInProcess && !useLegacyTools
const bridgeActive = !daemonControlMode && (enableDaemon || (enableBridge && !useSharedDaemonClient))

// Handle daemon lifecycle query/stop commands cleanly (without top-level await for CJS bundle compatibility)
if (daemonControlMode) {
  const socketPath = defaultDaemonSocketPath()
  if (enableDaemonStatus) {
    probeDaemon(socketPath, 1_500)
      .then((info) => {
        process.stdout.write(`${JSON.stringify({ running: Boolean(info), socketPath, daemon: info })}\n`)
        process.exit(info ? 0 : 1)
      })
      .catch((err) => {
        process.stderr.write(`${err instanceof Error ? err.message : String(err)}\n`)
        process.exit(1)
      })
  } else {
    stopDaemon(socketPath)
      .then((stopped) => {
        process.stdout.write(`${JSON.stringify({ stopped, socketPath })}\n`)
        process.exit(0)
      })
      .catch((err) => {
        process.stderr.write(`${err instanceof Error ? err.message : String(err)}\n`)
        process.exit(1)
      })
  }
}

// ---------------------------------------------------------------------------
// Stderr redirect: when STDIO transport is active, all console output → stderr
// (stdout is reserved for MCP JSON-RPC messages)
// ---------------------------------------------------------------------------

if (stdioActive) {
  const stderrWrite = (...stderrArgs: Parameters<typeof console.log>) => {
    process.stderr.write(`${stderrArgs.map(String).join(' ')}\n`)
  }
  console.log = stderrWrite
  console.error = stderrWrite
}

// ---------------------------------------------------------------------------
// TTY guard: STDIO transport requires piped stdin
// ---------------------------------------------------------------------------

if (stdioActive && process.stdin.isTTY) {
  console.error(
    `Error: --stdio requires piped stdin (stdout is reserved for MCP JSON-RPC).

Usage:
  Pipe a client:    echo '...' | node server/index.ts
  Claude Desktop:   Configure in claude_desktop_config.json with --stdio --bridge
  HTTP mode:        node server/index.ts --http --bridge
  All transports:   node server/index.ts --stdio --http --bridge

Flags (composable):
  --stdio   STDIO MCP transport (stdin/stdout) — default if no flags given
  --http    HTTP MCP transport on port ${MCP_HTTP_PORT}
  --bridge  HTTP/WS bridge server for PowerPoint add-in connection`,
  )
  process.exit(1)
}

// ---------------------------------------------------------------------------
// TLS mode (config-driven via BRIDGE_TLS env var)
// ---------------------------------------------------------------------------

const bridgeTls = process.env.BRIDGE_TLS === '1'

if (bridgeActive && bridgeTls && (!existsSync(BRIDGE_CERT_PATH) || !existsSync(BRIDGE_KEY_PATH))) {
  console.error(
    'Error: BRIDGE_TLS=1 but TLS certificate files not found.\n' +
      `  Expected: ${BRIDGE_CERT_PATH} and ${BRIDGE_KEY_PATH}\n` +
      '  Run: npm run setup-certs',
  )
  process.exit(1)
}

const BRIDGE_PORT =
  Number(process.env.BRIDGE_PORT) || (bridgeTls ? BRIDGE_DEFAULT_HTTPS_PORT : BRIDGE_DEFAULT_HTTP_PORT)

// ---------------------------------------------------------------------------
// Auto-sideload add-in manifest
// ---------------------------------------------------------------------------

function autoSideloadManifest(tls: boolean, port: number): void {
  // Sideloading copies the add-in manifest into PowerPoint's sandboxed container,
  // which triggers a macOS TCC prompt ("node would like to access data from other
  // apps"). We use a versioned marker file (.sideloaded) to skip sideloading when
  // the version/port hasn't changed, so the prompt only appears on first install or
  // after an update. Use `npm run sideload` to force re-install.
  const markerFile = resolve(PROJECT_ROOT, '.sideloaded')
  const pkgPath = resolve(PROJECT_ROOT, 'package.json')

  let currentVersion = 'unknown'
  try {
    const pkg = JSON.parse(readFileSync(pkgPath, 'utf8'))
    currentVersion = pkg.version
  } catch {}

  const markerValue = `${currentVersion}:${port}`

  try {
    const existing = readFileSync(markerFile, 'utf8').trim()
    if (existing === markerValue) {
      console.error('[sideload] Add-in already installed (use `npm run sideload` to update)')
      return
    }
    console.error(`[sideload] Config changed (${existing} → ${markerValue}), re-sideloading`)
  } catch {
    // marker doesn't exist — first install
  }

  const defaultPort = tls ? BRIDGE_DEFAULT_HTTPS_PORT : BRIDGE_DEFAULT_HTTP_PORT
  const wefDir = join(homedir(), 'Library/Containers/com.microsoft.Powerpoint/Data/Documents/wef')
  const manifestName = tls ? 'manifest-https.xml' : 'manifest.xml'
  const src = resolve(ADDIN_STATIC_DIR, manifestName)
  const dest = join(wefDir, 'manifest.xml')
  try {
    if (!existsSync(src)) return
    const template = readFileSync(src, 'utf8')
    const content = substituteManifestPort(template, defaultPort, port)
    mkdirSync(wefDir, { recursive: true })
    writeFileSync(dest, content)
    writeFileSync(markerFile, markerValue)
    console.error('[sideload] Add-in manifest installed for PowerPoint')
  } catch (err: unknown) {
    const msg = err instanceof Error ? err.message : String(err)
    console.error(`[sideload] Warning: could not sideload manifest: ${msg}`)
  }
}

// ---------------------------------------------------------------------------
// Shared state
// ---------------------------------------------------------------------------

const pool = new ConnectionPool()
const coordinator = new PresentationCoordinator()
const sharedVerdictStore = new VerdictStore()
const mcpHttpTransports = new Map<string, StreamableHTTPServerTransport>()

const daemonSocketPath = defaultDaemonSocketPath()
let activeBridgeClient: BridgeClient = useSharedDaemonClient
  ? new DaemonBridgeClient(daemonSocketPath, PKG_VERSION)
  : new InProcessBridgeClient(
      pool,
      {
        pid: process.pid,
        serverVersion: PKG_VERSION,
        protocolVersion: 1,
        bridgePort: BRIDGE_PORT,
        bridgeTls,
        socketPath: 'in-process',
        connections: 0,
      },
      coordinator,
      sharedVerdictStore,
    )

// ---------------------------------------------------------------------------
// Create an MCP server instance with tools registered
// ---------------------------------------------------------------------------

function createMcpServer(getSessionId: () => string | undefined, getActiveSessionCount: () => number): McpServer {
  const mcpServer = new McpServer({
    name: 'powerpoint-mcp',
    version: PKG_VERSION,
  })
  if (useLegacyTools) {
    registerTools(mcpServer, pool, getSessionId, getActiveSessionCount)
  } else {
    registerV2Tools(mcpServer, {
      bridge: activeBridgeClient,
      serverVersion: PKG_VERSION,
      transportMode: stdioActive && httpActive ? 'stdio+http' : stdioActive ? 'stdio' : 'http',
      verdictStore: sharedVerdictStore,
    })
  }
  return mcpServer
}

// ---------------------------------------------------------------------------
// MIME type map (for bridge static file serving)
// ---------------------------------------------------------------------------

const MIME_TYPES = {
  '.html': 'text/html; charset=UTF-8',
  '.js': 'text/javascript',
  '.css': 'text/css',
  '.json': 'application/json',
  '.png': 'image/png',
  '.ico': 'image/x-icon',
  '.xml': 'application/xml; charset=UTF-8',
} as const

type KnownExt = keyof typeof MIME_TYPES

function getMimeType(filePath: string): string {
  const ext = extname(filePath) as KnownExt
  return MIME_TYPES[ext] ?? 'application/octet-stream'
}

// ---------------------------------------------------------------------------
// MCP HTTP transport helpers
// ---------------------------------------------------------------------------

class RequestBodyTooLargeError extends Error {
  constructor() {
    super('Request body too large')
    this.name = 'RequestBodyTooLargeError'
  }
}

// A response can no longer be written once the underlying socket has been torn
// down (e.g. the client disconnected mid-upload) — writing to it would throw or
// emit an unhandled 'error' event and crash the process.
function respondJson(res: ServerResponse, statusCode: number, payload: unknown): void {
  if (res.headersSent || res.writableEnded || res.socket?.destroyed) return
  res.writeHead(statusCode, { 'Content-Type': 'application/json' })
  res.end(JSON.stringify(payload))
}

function parseJsonBody(req: IncomingMessage): Promise<unknown> {
  const { promise, resolve, reject } = Promise.withResolvers<unknown>()
  const chunks: Buffer[] = []
  let receivedBytes = 0
  let tooLarge = false

  // Bound memory while reading: once the running total crosses the limit,
  // stop pushing further chunks (and drop what's buffered) instead of
  // concatenating an unbounded body before rejecting.
  req.on('data', (chunk: Buffer) => {
    receivedBytes += chunk.length
    if (receivedBytes > MAX_HTTP_BODY_BYTES) {
      tooLarge = true
      chunks.length = 0
      return
    }
    chunks.push(chunk)
  })

  req.once('end', () => {
    if (tooLarge) {
      reject(new RequestBodyTooLargeError())
      return
    }
    try {
      resolve(JSON.parse(Buffer.concat(chunks).toString()))
    } catch {
      reject(new Error('Invalid JSON body'))
    }
  })

  req.once('error', reject)
  // Fires when the client disconnects before 'end' — settle the promise
  // instead of leaving the request (and this call) hanging. A promise only
  // honors its first settle, so this is a no-op if 'end' already resolved.
  req.once('close', () => reject(new Error('Request closed before completion')))

  return promise
}

function createMcpHttpSession(transport: StreamableHTTPServerTransport): McpServer {
  return createMcpServer(
    () => transport.sessionId ?? undefined,
    () => mcpHttpTransports.size,
  )
}

async function handleMcpPost(req: IncomingMessage, res: ServerResponse): Promise<void> {
  try {
    const body = await parseJsonBody(req)
    const sessionId = req.headers['mcp-session-id'] as string | undefined

    if (sessionId && mcpHttpTransports.has(sessionId)) {
      await mcpHttpTransports.get(sessionId)!.handleRequest(req, res, body)
    } else if (!sessionId && isInitializeRequest(body)) {
      const transport = new StreamableHTTPServerTransport({
        sessionIdGenerator: () => randomUUID(),
        enableDnsRebindingProtection: true,
        allowedHosts: [`127.0.0.1:${MCP_HTTP_PORT}`, `localhost:${MCP_HTTP_PORT}`],
        onsessioninitialized: (sid) => {
          mcpHttpTransports.set(sid, transport)
          console.error(`MCP HTTP session initialized: ${sid}`)
        },
      })
      transport.onclose = () => {
        const sid = transport.sessionId
        if (sid) {
          mcpHttpTransports.delete(sid)
          clearSessionWarnings(sid)
          console.error(`MCP HTTP session closed: ${sid}`)
        }
      }
      const mcpServer = createMcpHttpSession(transport)
      await mcpServer.connect(transport)
      await transport.handleRequest(req, res, body)
    } else {
      res.writeHead(400, { 'Content-Type': 'application/json' })
      res.end(
        JSON.stringify({ jsonrpc: '2.0', error: { code: -32000, message: 'Bad request: no valid session' }, id: null }),
      )
    }
  } catch (err) {
    if (err instanceof RequestBodyTooLargeError) {
      respondJson(res, 413, {
        jsonrpc: '2.0',
        error: { code: -32600, message: `Request body too large (max ${MAX_HTTP_BODY_BYTES} bytes)` },
        id: null,
      })
      return
    }
    console.error('MCP HTTP POST error:', err)
    respondJson(res, 500, { jsonrpc: '2.0', error: { code: -32603, message: 'Internal error' }, id: null })
  }
}

async function handleMcpGet(req: IncomingMessage, res: ServerResponse): Promise<void> {
  const sessionId = req.headers['mcp-session-id'] as string | undefined
  if (!sessionId || !mcpHttpTransports.has(sessionId)) {
    res.writeHead(400, { 'Content-Type': 'application/json' })
    res.end(
      JSON.stringify({ jsonrpc: '2.0', error: { code: -32000, message: 'Invalid or missing session ID' }, id: null }),
    )
    return
  }
  await mcpHttpTransports.get(sessionId)!.handleRequest(req, res)
}

async function handleMcpDelete(req: IncomingMessage, res: ServerResponse): Promise<void> {
  const sessionId = req.headers['mcp-session-id'] as string | undefined
  if (!sessionId || !mcpHttpTransports.has(sessionId)) {
    res.writeHead(400, { 'Content-Type': 'application/json' })
    res.end(
      JSON.stringify({ jsonrpc: '2.0', error: { code: -32000, message: 'Invalid or missing session ID' }, id: null }),
    )
    return
  }
  await mcpHttpTransports.get(sessionId)!.handleRequest(req, res)
}

// ---------------------------------------------------------------------------
// Static file handler (for bridge server)
// ---------------------------------------------------------------------------

function serveStatic(req: IncomingMessage, res: ServerResponse): void {
  const rawUrl = (req.url ?? '/').split('?')[0]

  // /health is polled by the e2e harness via Node fetch (CORS does not apply there).
  // It must NOT carry Access-Control-Allow-Origin / Access-Control-Allow-Private-Network,
  // so a page on a public origin cannot read its body (which leaks the live connection count).
  if (rawUrl === '/health' && req.method === 'GET') {
    res.writeHead(200, { 'Content-Type': 'application/json' })
    res.end(JSON.stringify({ status: 'ok', connections: pool.size }))
    return
  }

  // Permissive CORS + Private Network Access headers are scoped to the public add-in
  // assets (HTML/JS/CSS/icons) and the manifest XML that WAC fetches cross-origin —
  // they are NOT emitted blanket on every route (notably not on /health above).
  // WAC (officeapps.live.com) fetches these from localhost, a public→loopback request.
  // Chrome sends an OPTIONS preflight with Access-Control-Request-Private-Network:true and
  // only proceeds if the response includes Access-Control-Allow-Private-Network:true.
  if (req.method === 'OPTIONS') {
    res.writeHead(204, {
      'Access-Control-Allow-Origin': '*',
      'Access-Control-Allow-Methods': 'GET, OPTIONS',
      'Access-Control-Allow-Headers': 'Content-Type',
      'Access-Control-Allow-Private-Network': 'true',
    })
    res.end()
    return
  }

  const urlPath = rawUrl === '/' ? '/index.html' : rawUrl
  console.error(`[bridge] GET ${rawUrl}`)
  const filePath = resolve(join(ADDIN_STATIC_DIR, urlPath))

  const relToStaticDir = relative(ADDIN_STATIC_DIR, filePath)
  if (relToStaticDir.startsWith('..') || resolve(ADDIN_STATIC_DIR, relToStaticDir) !== filePath) {
    res.writeHead(403, { 'Content-Type': 'text/plain' })
    res.end('403 Forbidden')
    return
  }

  if (!existsSync(filePath)) {
    res.writeHead(404, { 'Content-Type': 'text/plain' })
    res.end('404 Not Found')
    return
  }

  const raw = readFileSync(filePath)
  const mimeType = getMimeType(filePath)
  // For XML manifests served over the bridge, substitute the default port with
  // the actual running port so the taskpane SourceLocation URLs are correct.
  const content =
    extname(filePath) === '.xml'
      ? substituteManifestPort(
          raw.toString(),
          bridgeTls ? BRIDGE_DEFAULT_HTTPS_PORT : BRIDGE_DEFAULT_HTTP_PORT,
          BRIDGE_PORT,
        )
      : raw
  res.writeHead(200, {
    'Content-Type': mimeType,
    'Access-Control-Allow-Origin': '*',
    'Access-Control-Allow-Private-Network': 'true',
  })
  res.end(content)
}

// ---------------------------------------------------------------------------
// Start: Bridge server (HTTP or HTTPS based on BRIDGE_TLS)
// ---------------------------------------------------------------------------

if (bridgeActive) {
  autoSideloadManifest(bridgeTls, BRIDGE_PORT)

  const bridgeServer = bridgeTls
    ? createHttpsServer({ cert: readFileSync(BRIDGE_CERT_PATH), key: readFileSync(BRIDGE_KEY_PATH) }, serveStatic)
    : createHttpServer(serveStatic)

  // The add-in's own served page is the only script that ever opens this
  // WebSocket: addin/app.js builds the URL from `window.location`
  // (`${protocol}//${host}`), and both supported hosts navigate straight to
  // this bridge origin — PowerPoint for Mac's webview loads the taskpane
  // from it directly, and PowerPoint Web's taskpane iframe also navigates to
  // it (the WAC host frame at officeapps.live.com never runs this script, it
  // only fetches static assets cross-origin, which is a separate CORS path
  // above). So the one legitimate Origin is this bridge's own origin at
  // whatever scheme/port it is actually serving. A missing or malformed
  // Origin means the client isn't a browser/webview add-in host at all — a
  // real one always sends Origin per RFC 6455 §4.1 — so both are rejected
  // the same way as a foreign origin, before the socket can ever send
  // `ready` and register in the pool. This is an origin policy, not
  // authentication (see README "Security" — MCP auth remains deferred).
  const allowedBridgeOrigin = `${bridgeTls ? 'https' : 'http'}://localhost:${BRIDGE_PORT}`

  const wss = new WebSocketServer({
    server: bridgeServer,
    verifyClient: (info, callback) => {
      if (info.origin === allowedBridgeOrigin) {
        callback(true)
        return
      }
      console.error(`[bridge] Rejected WebSocket upgrade from origin: ${info.origin || '(missing)'}`)
      callback(false, 403, 'Forbidden')
    },
  })

  wss.on('connection', (ws: WebSocket) => {
    console.error(`[${new Date().toISOString()}] Add-in WebSocket connected`)

    ws.on('message', (data: Buffer) => {
      let msg: { type?: string; id?: string; data?: unknown; error?: { message?: string }; documentUrl?: string }
      try {
        msg = JSON.parse(data.toString())
      } catch {
        console.error('Invalid JSON from add-in:', data.toString())
        return
      }

      if ((msg.type === 'response' || msg.type === 'error') && msg.id) {
        pool.handleResponse(msg.id, msg.type, msg.data, msg.error?.message)
      }

      if (msg.type === 'ready') {
        const documentUrl = typeof msg.documentUrl === 'string' && msg.documentUrl.length > 0 ? msg.documentUrl : null
        const presentationId = pool.generateId(documentUrl)
        pool.add(presentationId, {
          ws,
          ready: true,
          presentationId,
          filePath: documentUrl,
        })
        console.error(`[${new Date().toISOString()}] Add-in ready: ${presentationId}`)
      }
    })

    ws.on('close', () => {
      const disconnectedId = pool.removeBySocket(ws)
      if (disconnectedId) {
        console.error(`[${new Date().toISOString()}] Add-in disconnected: ${disconnectedId}`)
      }
      pool.rejectPendingForSocket(ws)
    })

    ws.on('error', (err: Error) => {
      console.error('Add-in WebSocket error:', err.message)
    })
  })

  const bridgeScheme = bridgeTls ? 'https' : 'http'
  const bridgeWsScheme = bridgeTls ? 'wss' : 'ws'

  bridgeServer.on('error', (err: NodeJS.ErrnoException) => {
    if (err.code === 'EADDRINUSE') {
      console.error(`Error: Port ${BRIDGE_PORT} is already in use. Another bridge instance may be running.`)
      process.exit(1)
    }
    throw err
  })

  bridgeServer.listen(BRIDGE_PORT, '127.0.0.1', () => {
    console.error('Bridge server running')
    console.error(`  ${bridgeScheme.toUpperCase()}: ${bridgeScheme}://localhost:${BRIDGE_PORT}`)
    console.error(`  ${bridgeWsScheme.toUpperCase()}:  ${bridgeWsScheme}://localhost:${BRIDGE_PORT}`)

    if (enableDaemon) {
      let shuttingDown = false
      let ipcHandle: Awaited<ReturnType<typeof startDaemonIpcServer>> | null = null
      const shutdownDaemon = async () => {
        if (shuttingDown) return
        shuttingDown = true
        // P2-13: Install bounded forced-exit deadline BEFORE awaiting any I/O cleanup
        // so stuck sockets or open connections can never block daemon termination.
        const forceTimer = setTimeout(() => process.exit(0), 1_500)
        forceTimer.unref()
        console.error('Shutting down shared bridge daemon...')
        try {
          await ipcHandle?.close()
        } catch {}
        for (const client of wss.clients) {
          try {
            client.terminate()
          } catch {}
        }
        wss.close()
        if (typeof bridgeServer.closeAllConnections === 'function') {
          bridgeServer.closeAllConnections()
        }
        bridgeServer.close(() => process.exit(0))
      }

      startDaemonIpcServer({
        pool,
        coordinator,
        verdictStore: sharedVerdictStore,
        serverVersion: PKG_VERSION,
        bridgePort: BRIDGE_PORT,
        bridgeTls,
        socketPath: daemonSocketPath,
        onShutdownRequested: () => {
          void shutdownDaemon()
        },
      })
        .then((handle) => {
          ipcHandle = handle
          console.error(`  Daemon IPC: ${handle.socketPath}`)
        })
        .catch((err) => {
          console.error(`Error starting daemon IPC server: ${err instanceof Error ? err.message : String(err)}`)
          process.exit(1)
        })

      process.once('SIGTERM', () => {
        void shutdownDaemon()
      })
      process.once('SIGINT', () => {
        void shutdownDaemon()
      })
    }
  })
}

// ---------------------------------------------------------------------------
// Start: HTTP MCP transport (on MCP_HTTP_PORT)
// ---------------------------------------------------------------------------

if (httpActive) {
  function handleMcpHttpRequest(req: IncomingMessage, res: ServerResponse): void {
    const url = (req.url ?? '/').split('?')[0]

    if (url === '/health' && req.method === 'GET') {
      res.writeHead(200, { 'Content-Type': 'application/json' })
      res.end(
        JSON.stringify({
          status: 'ok',
          connections: pool.size,
          sessions: mcpHttpTransports.size,
          bridge: bridgeActive,
        }),
      )
      return
    }

    if (url === '/mcp') {
      if (req.method === 'POST') {
        handleMcpPost(req, res)
      } else if (req.method === 'GET') {
        handleMcpGet(req, res)
      } else if (req.method === 'DELETE') {
        handleMcpDelete(req, res)
      } else {
        res.writeHead(405)
        res.end()
      }
      return
    }

    res.writeHead(404, { 'Content-Type': 'text/plain' })
    res.end('MCP endpoint is at /mcp')
  }

  const mcpHttpServer = createHttpServer(handleMcpHttpRequest)
  mcpHttpServer.on('error', (err: NodeJS.ErrnoException) => {
    if (err.code === 'EADDRINUSE') {
      console.error(`Error: Port ${MCP_HTTP_PORT} is already in use. Another instance may be running.`)
      process.exit(1)
    }
    throw err
  })
  mcpHttpServer.listen(MCP_HTTP_PORT, '127.0.0.1', () => {
    console.error(`  MCP HTTP: http://localhost:${MCP_HTTP_PORT}/mcp`)
  })
}

// ---------------------------------------------------------------------------
// Start: STDIO MCP transport
// ---------------------------------------------------------------------------

if (stdioActive) {
  const startStdio = async () => {
    if (useSharedDaemonClient && enableBridge) {
      const entryScript = process.argv[1]
      if (entryScript) {
        try {
          const info = await ensureDaemonRunning({
            spawnCommand: process.execPath,
            spawnArgs: [...process.execArgv, entryScript, '--daemon'],
            env: {
              ...process.env,
              BRIDGE_PORT: String(BRIDGE_PORT),
              BRIDGE_TLS: bridgeTls ? '1' : '0',
            },
            waitTimeoutMs: 8_000,
          })
          activeBridgeClient = new DaemonBridgeClient(info.socketPath, PKG_VERSION)
          console.error(`Attached to shared bridge daemon (pid=${info.pid}, socket=${info.socketPath})`)
        } catch (err) {
          // Keep DaemonBridgeClient attached so deck_status can diagnose the exact failure layer
          console.error(
            `Warning: Could not auto-start shared bridge daemon: ${err instanceof Error ? err.message : String(err)}`,
          )
        }
      }
    }
    const stdioTransport = new StdioServerTransport()
    const stdioMcpServer = createMcpServer(
      () => 'stdio',
      () => 1,
    )
    await stdioMcpServer.connect(stdioTransport)
    console.error('MCP STDIO transport running')
  }
  void startStdio()
}

// ---------------------------------------------------------------------------
// Version check (non-blocking, fire-and-forget)
// ---------------------------------------------------------------------------

if (!daemonControlMode) {
  runVersionCheck(PKG_VERSION)

  const activeInterfaces = [
    enableDaemon && 'Daemon',
    stdioActive && 'STDIO',
    httpActive && `HTTP(:${MCP_HTTP_PORT})`,
    bridgeActive && `Bridge(:${BRIDGE_PORT})`,
    useSharedDaemonClient && enableBridge && 'SharedDaemonClient',
    useLegacyTools ? 'Tools:legacy-26' : 'Tools:v2-7',
  ]
    .filter(Boolean)
    .join(' + ')

  console.error(`powerpoint-mcp started [${activeInterfaces}]`)
  if (!bridgeActive && !useSharedDaemonClient) {
    console.error('  Note: Bridge not active. Tools requiring the add-in will return errors.')
  }
}
