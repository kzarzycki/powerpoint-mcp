import { lstatSync, mkdtempSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, describe, expect, it, vi } from 'vitest'
import type { WebSocket } from 'ws'
import { ConnectionPool } from '../bridge.ts'
import {
  DAEMON_PROTOCOL_VERSION,
  DaemonBridgeClient,
  diagnoseBridgeStatus,
  InProcessBridgeClient,
  ipcCall,
  PresentationCoordinator,
  startDaemonIpcServer,
} from './daemon.ts'

const tempDirs: string[] = []
function makeTempDir(): string {
  const dir = mkdtempSync(join(tmpdir(), 'ppt-v2-daemon-'))
  tempDirs.push(dir)
  return dir
}

function mockWs(): WebSocket {
  return {
    readyState: 1,
    send: vi.fn(),
  } as unknown as WebSocket
}

afterEach(() => {
  while (tempDirs.length > 0) {
    rmSync(tempDirs.pop()!, { recursive: true, force: true })
  }
})

describe('v2 daemon IPC, trust model, concurrency, and 5-layer diagnostics', () => {
  it('binds a 0600 Unix socket inside a 0700 directory, rejects protocol mismatch, and proxies commands', async () => {
    const dir = makeTempDir()
    const sockDir = join(dir, 'runtime')
    const socketPath = join(sockDir, 'daemon.sock')
    const pool = new ConnectionPool()
    const ws = mockWs()
    pool.add('deck-1', { ws, ready: true, presentationId: 'deck-1', filePath: '/tmp/deck.pptx' })

    const handle = await startDaemonIpcServer({
      socketPath,
      pool,
      serverVersion: '2.0.0',
      bridgePort: 8080,
      bridgeTls: false,
    })

    try {
      // Verify 0700 dir + 0600 socket permissions
      expect(lstatSync(sockDir).mode & 0o777).toBe(0o700)
      expect(lstatSync(socketPath).mode & 0o777).toBe(0o600)

      // Reject incompatible protocol version with actionable message
      await expect(
        ipcCall(socketPath, 'hello', undefined, { protocolVersion: DAEMON_PROTOCOL_VERSION + 99 }),
      ).rejects.toThrow(/protocol mismatch/i)

      // Attach via DaemonBridgeClient
      const client = new DaemonBridgeClient(socketPath)
      const info = await client.getDaemonInfo()
      expect(info?.protocolVersion).toBe(DAEMON_PROTOCOL_VERSION)
      expect(info?.connections).toBe(1)

      const presentations = await client.listPresentations()
      expect(presentations).toHaveLength(1)
      expect(presentations[0]!.presentationId).toBe('deck-1')
      expect(presentations[0]!.revision).toBe(1)

      expect(await client.bumpRevision('deck-1')).toBe(2)
      expect(await client.getRevision('deck-1')).toBe(2)

      // Proxy a command through the daemon to the connected add-in
      const sendPromise = client.sendCommand('getCapabilities', {}, 'deck-1', 5_000)
      await vi.waitFor(() => expect(ws.send).toHaveBeenCalledTimes(1))
      const payload = JSON.parse((ws.send as ReturnType<typeof vi.fn>).mock.calls[0]![0] as string)
      expect(payload.action).toBe('getCapabilities')
      pool.handleResponse(payload.id, 'response', { 'PowerPointApi_1.10': true })

      const res = await sendPromise
      expect(res.presentationId).toBe('deck-1')
      expect(res.data).toEqual({ 'PowerPointApi_1.10': true })
    } finally {
      await handle.close()
    }
  })

  it('serializes concurrent mutations per presentation in FIFO order', async () => {
    const coordinator = new PresentationCoordinator()
    const order: string[] = []

    const p1 = coordinator.withLock('deck-a', async () => {
      order.push('start-1')
      await new Promise((r) => setTimeout(r, 30))
      order.push('end-1')
    })
    const p2 = coordinator.withLock('deck-a', async () => {
      order.push('start-2')
      order.push('end-2')
    })
    await Promise.all([p1, p2])
    expect(order).toEqual(['start-1', 'end-1', 'start-2', 'end-2'])
  })

  it('reports exact failing layer across all 5 diagnostic layers', async () => {
    // 1. Offline daemon -> fails at daemon layer
    const offlineClient = new DaemonBridgeClient(join(makeTempDir(), 'missing.sock'))
    const r1 = await diagnoseBridgeStatus({
      bridge: offlineClient,
      serverVersion: '2.0.0',
      transportMode: 'STDIO',
    })
    expect(r1.healthy).toBe(false)
    expect(r1.layers.find((l) => l.layer === 'daemon')?.status).toBe('error')
    expect(r1.nextAction).toContain('--daemon')

    // 2. Running bridge with 0 add-ins -> fails at addin layer
    const pool = new ConnectionPool()
    const inProc = new InProcessBridgeClient(pool)
    const r2 = await diagnoseBridgeStatus({
      bridge: inProc,
      serverVersion: '2.0.0',
      transportMode: 'STDIO + Bridge',
    })
    expect(r2.healthy).toBe(false)
    expect(r2.layers.find((l) => l.layer === 'daemon')?.status).toBe('ok')
    expect(r2.layers.find((l) => l.layer === 'addin')?.status).toBe('error')
    expect(r2.nextAction).toContain('PowerPoint')

    // 3. Connected add-in answering getCapabilities -> all 5 layers healthy!
    const ws = mockWs()
    pool.add('live.pptx', { ws, ready: true, presentationId: 'live.pptx', filePath: '/tmp/live.pptx' })
    const statusPromise = diagnoseBridgeStatus({
      bridge: inProc,
      serverVersion: '2.0.0',
      transportMode: 'STDIO + Bridge',
    })
    await vi.waitFor(() => expect(ws.send).toHaveBeenCalledTimes(1))
    const sent = JSON.parse((ws.send as ReturnType<typeof vi.fn>).mock.calls[0]![0] as string)
    pool.handleResponse(sent.id, 'response', { 'PowerPointApi_1.8': true, 'PowerPointApi_1.10': true })

    const r3 = await statusPromise
    expect(r3.healthy).toBe(true)
    expect(r3.layers.every((l) => l.status === 'ok')).toBe(true)
    expect(r3.capabilities?.['PowerPointApi_1.10']).toBe(true)
  })
})
