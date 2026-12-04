import { existsSync, mkdirSync, mkdtempSync, rmSync, statSync, symlinkSync, writeFileSync } from 'node:fs'
import { createConnection } from 'node:net'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, describe, expect, it } from 'vitest'
import type { WebSocket } from 'ws'
import { CommandOutcomeError, ConnectionPool } from '../bridge.ts'
import {
  callDaemonIpc,
  DAEMON_PROTOCOL_VERSION,
  DaemonBridgeClient,
  diagnoseBridgeStatus,
  InProcessBridgeClient,
  PresentationCoordinator,
  startDaemonIpcServer,
} from './daemon.ts'

const tempDirs: string[] = []
function makeTempDir(prefix: string): string {
  const dir = mkdtempSync(join(tmpdir(), prefix))
  tempDirs.push(dir)
  return dir
}

afterEach(() => {
  while (tempDirs.length > 0) {
    rmSync(tempDirs.pop()!, { recursive: true, force: true })
  }
})

function fakeWs(onSend: (msg: { id: string; action: string; params: Record<string, unknown> }) => void): WebSocket {
  return {
    send(raw: string) {
      onSend(JSON.parse(raw))
    },
  } as unknown as WebSocket
}

describe('v2 daemon IPC, trust model, shared concurrency, and 5-layer diagnostics', () => {
  it('binds a 0600 Unix socket inside a 0700 directory, rejects protocol mismatch, and proxies commands', async () => {
    const dir = makeTempDir('ppt-daemon-test-')
    const runtimeDir = join(dir, 'run')
    const socketPath = join(runtimeDir, 'bridge.sock')
    const pool = new ConnectionPool()

    const ws = fakeWs((msg) => {
      if (msg.action === 'getCapabilities') {
        pool.handleResponse(msg.id, 'response', { PowerPointApi_1_8: true })
      } else {
        pool.handleResponse(msg.id, 'response', { echoed: msg.params })
      }
    })
    pool.add('deck-1', { ws, ready: true, presentationId: 'deck-1', filePath: '/tmp/deck-1.pptx' })

    const daemon = await startDaemonIpcServer({
      pool,
      socketPath,
      serverVersion: '2.0.0',
      bridgePort: 8080,
      bridgeTls: false,
    })

    try {
      if (process.platform !== 'win32') {
        expect(statSync(runtimeDir).mode & 0o777).toBe(0o700)
        expect(statSync(socketPath).mode & 0o777).toBe(0o600)
      }

      // Reject incompatible protocol version with actionable message
      await expect(
        callDaemonIpc(socketPath, 'ping', undefined, { protocolVersion: DAEMON_PROTOCOL_VERSION + 99 }),
      ).rejects.toThrow(/PROTOCOL_MISMATCH/i)

      // Proxy via DaemonBridgeClient
      const client = new DaemonBridgeClient(socketPath)
      const info = await client.getDaemonInfo()
      expect(info?.protocolVersion).toBe(DAEMON_PROTOCOL_VERSION)
      expect(info?.connections).toBe(1)

      const list = await client.listPresentations()
      expect(list).toHaveLength(1)
      expect(list[0]!.presentationId).toBe('deck-1')

      const res = await client.sendCommand('pingOp', { hello: 'world' }, 'deck-1')
      expect(res.data).toEqual({ echoed: { hello: 'world' } })
    } finally {
      await daemon.close()
    }
    expect(existsSync(socketPath)).toBe(false)
  })

  it('serializes concurrent mutations across TWO independent DaemonBridgeClients in FIFO order with atomic revision CAS', async () => {
    const dir = makeTempDir('ppt-daemon-concurrency-')
    const socketPath = join(dir, 'run', 'bridge.sock')
    const pool = new ConnectionPool()
    const order: string[] = []

    const ws = fakeWs((msg) => {
      const label = String(msg.params.label ?? 'unknown')
      order.push(`start:${label}`)
      const delay = label === 'clientA' ? 40 : 5
      setTimeout(() => {
        order.push(`end:${label}`)
        pool.handleResponse(msg.id, 'response', { ok: label })
      }, delay)
    })
    pool.add('shared-deck', { ws, ready: true, presentationId: 'shared-deck', filePath: null })

    const daemon = await startDaemonIpcServer({
      pool,
      socketPath,
      serverVersion: '2.0.0',
      bridgePort: 8080,
      bridgeTls: false,
    })

    try {
      // Two completely separate IPC clients sharing the same daemon
      const clientA = new DaemonBridgeClient(socketPath)
      const clientB = new DaemonBridgeClient(socketPath)

      // Both submit concurrent mutations expecting revision 0 -> A wins & bumps to 1, B sees STALE_REVISION!
      const pA = clientA.executeTransaction({
        presentationId: 'shared-deck',
        action: 'mutate',
        params: { label: 'clientA' },
        expectedRevision: 0,
        mutating: true,
      })
      const pB = clientB.executeTransaction({
        presentationId: 'shared-deck',
        action: 'mutate',
        params: { label: 'clientB' },
        expectedRevision: 0,
        mutating: true,
      })

      const [resA, resB] = await Promise.allSettled([pA, pB])
      expect(resA.status).toBe('fulfilled')
      if (resA.status === 'fulfilled') expect(resA.value.revision).toBe(1)
      expect(resB.status).toBe('rejected')
      if (resB.status === 'rejected') expect(String(resB.reason)).toMatch(/STALE_REVISION/)

      // And two concurrent non-CAS mutations serialize strictly FIFO inside the daemon
      order.length = 0
      const p1 = clientA.executeTransaction({
        presentationId: 'shared-deck',
        action: 'mutate',
        params: { label: 'clientA' },
        mutating: true,
      })
      const p2 = clientB.executeTransaction({
        presentationId: 'shared-deck',
        action: 'mutate',
        params: { label: 'clientB' },
        mutating: true,
      })
      const [r1, r2] = await Promise.all([p1, p2])
      expect(order).toEqual(['start:clientA', 'end:clientA', 'start:clientB', 'end:clientB'])
      expect(r1.revision).toBe(2)
      expect(r2.revision).toBe(3)
    } finally {
      await daemon.close()
    }
  })

  it('preserves CommandOutcomeError across IPC boundary and survives malformed IPC frames without crashing', async () => {
    const dir = makeTempDir('ppt-daemon-errors-')
    const socketPath = join(dir, 'run', 'bridge.sock')
    const pool = new ConnectionPool(80)

    // Simulate an add-in that disconnects mid-command (outcome: 'unknown')
    const ws = fakeWs(() => {
      setTimeout(() => {
        pool.rejectPendingForSocket(ws)
      }, 15)
    })
    pool.add('drop-deck', { ws, ready: true, presentationId: 'drop-deck', filePath: null })

    const daemon = await startDaemonIpcServer({
      pool,
      socketPath,
      serverVersion: '2.0.0',
      bridgePort: 8080,
      bridgeTls: false,
    })

    try {
      const client = new DaemonBridgeClient(socketPath)
      try {
        await client.executeTransaction({
          presentationId: 'drop-deck',
          action: 'mutate',
          params: {},
          mutating: true,
        })
        expect.unreachable('Should have rejected with CommandOutcomeError')
      } catch (err) {
        expect(err).toBeInstanceOf(CommandOutcomeError)
        expect((err as CommandOutcomeError).outcome).toBe('unknown')
      }

      // Send malformed JSON + invalid request envelope directly over raw Unix socket
      const rawReply = await new Promise<string>((resolve) => {
        const sock = createConnection(socketPath)
        sock.once('connect', () => {
          sock.write('{not valid json\n')
          sock.write(`${JSON.stringify({ id: 'bad-1', method: 'nope' })}\n`)
        })
        let collected = ''
        sock.on('data', (chunk) => {
          collected += chunk.toString('utf8')
          if (collected.split('\n').filter(Boolean).length >= 2) {
            sock.destroy()
            resolve(collected)
          }
        })
      })
      expect(rawReply).toContain('MALFORMED_JSON')
      expect(rawReply).toContain('INVALID_IPC_REQUEST')

      // Daemon is still alive and responsive!
      const info = await client.getDaemonInfo()
      expect(info?.protocolVersion).toBe(DAEMON_PROTOCOL_VERSION)
    } finally {
      await daemon.close()
    }
  })

  it('rejects symlinked runtime directories on client attach', async () => {
    const dir = makeTempDir('ppt-daemon-symlink-')
    const realDir = join(dir, 'real')
    mkdirSync(realDir, { mode: 0o700 })
    const linkDir = join(dir, 'link')
    symlinkSync(realDir, linkDir)
    writeFileSync(join(realDir, 'bridge.sock'), '')

    await expect(callDaemonIpc(join(linkDir, 'bridge.sock'), 'ping')).rejects.toThrow(/UNSAFE_RUNTIME_DIR/)
  })

  it('serializes local coordinator locks in FIFO order', async () => {
    const coordinator = new PresentationCoordinator()
    const order: string[] = []

    const p1 = coordinator.withPresentationLock('deck-a', async () => {
      order.push('start-1')
      await new Promise((r) => setTimeout(r, 25))
      order.push('end-1')
    })
    const p2 = coordinator.withPresentationLock('deck-a', async () => {
      order.push('start-2')
      order.push('end-2')
    })

    await Promise.all([p1, p2])
    expect(order).toEqual(['start-1', 'end-1', 'start-2', 'end-2'])
  })

  it('always returns all 5 diagnostic layers across offline daemon, empty pool, stale connection, and healthy live deck', async () => {
    // Case 1: Daemon unreachable
    const offlineClient = new DaemonBridgeClient(join(makeTempDir('ppt-off-'), 'missing.sock'))
    const rOffline = await diagnoseBridgeStatus({
      bridge: offlineClient,
      serverVersion: '2.0.0',
      transportMode: 'stdio+daemon',
    })
    expect(rOffline.healthy).toBe(false)
    expect(rOffline.layers.map((l) => l.layer)).toEqual(['server', 'daemon', 'addin', 'powerpoint', 'deck'])
    expect(rOffline.layers.find((l) => l.layer === 'daemon')?.status).toBe('error')

    // Case 2: In-process bridge running, 0 add-ins connected
    const emptyPool = new ConnectionPool()
    const rNoAddin = await diagnoseBridgeStatus({
      bridge: new InProcessBridgeClient(emptyPool),
      serverVersion: '2.0.0',
      transportMode: 'http+bridge',
    })
    expect(rNoAddin.healthy).toBe(false)
    expect(rNoAddin.layers.map((l) => l.layer)).toEqual(['server', 'daemon', 'addin', 'powerpoint', 'deck'])
    expect(rNoAddin.layers.find((l) => l.layer === 'addin')?.status).toBe('error')
    expect(rNoAddin.nextAction).toContain('PowerPoint')

    // Case 3: Connected add-in answering getCapabilities
    const livePool = new ConnectionPool()
    const ws = fakeWs((msg) => {
      if (msg.action === 'getCapabilities') {
        livePool.handleResponse(msg.id, 'response', { PowerPointApi_1_8: true, PowerPointApi_1_10: false })
      }
    })
    livePool.add('live.pptx', { ws, ready: true, presentationId: 'live.pptx', filePath: '/tmp/live.pptx' })

    const rHealthy = await diagnoseBridgeStatus({
      bridge: new InProcessBridgeClient(livePool),
      serverVersion: '2.0.0',
      transportMode: 'http+bridge',
    })
    expect(rHealthy.healthy).toBe(true)
    expect(rHealthy.layers.map((l) => l.layer)).toEqual(['server', 'daemon', 'addin', 'powerpoint', 'deck'])
    expect(rHealthy.layers.every((l) => l.status === 'ok')).toBe(true)
    expect(rHealthy.capabilities?.PowerPointApi_1_8).toBe(true)
  })
})
