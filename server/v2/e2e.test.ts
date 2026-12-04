import { execFileSync } from 'node:child_process'
import { cpSync, existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { createServer } from 'node:net'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { deflateSync } from 'node:zlib'
import { Client } from '@modelcontextprotocol/sdk/client/index.js'
import { StdioClientTransport } from '@modelcontextprotocol/sdk/client/stdio.js'
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js'
import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js'
import { afterEach, describe, expect, it } from 'vitest'
import { WebSocket } from 'ws'
import { ConnectionPool } from '../bridge.ts'
import { composeSlide } from './compose.ts'
import { InProcessBridgeClient } from './daemon.ts'
import { buildSyntheticPptx } from './offline-extractor.ts'
import { DEFAULT_VISUAL_RUBRIC, VerdictStore } from './quality-engine.ts'
import { detectLibreOfficeVersion, isValidPngBuffer } from './renderer.ts'
import { compileDeckSdkScript, getSdkReference } from './sdk.ts'
import { registerV2Tools, V2_TOOL_NAMES } from './tools.ts'

const REPO_ROOT = resolve(import.meta.dirname, '..', '..')
const DIST_CJS = resolve(REPO_ROOT, 'dist', 'index.cjs')
const ADDIN_DIR = resolve(REPO_ROOT, 'addin')
const PKG_JSON = resolve(REPO_ROOT, 'package.json')

const tempDirs: string[] = []
function makeTempDir(prefix: string): string {
  const dir = mkdtempSync(join(tmpdir(), prefix))
  tempDirs.push(dir)
  return dir
}

afterEach(() => {
  while (tempDirs.length > 0) {
    const dir = tempDirs.pop()!
    try {
      rmSync(dir, { recursive: true, force: true })
    } catch {}
  }
})

// Minimal valid CRC-32 + zlib PNG for simulated live PowerPoint getImageAsBase64
function makeValidPngBase64(width = 32, height = 18): string {
  const crcTable = new Uint32Array(256)
  for (let n = 0; n < 256; n++) {
    let c = n
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1
    crcTable[n] = c >>> 0
  }
  const crc32 = (buf: Buffer): number => {
    let c = 0xffffffff
    for (let i = 0; i < buf.length; i++) c = crcTable[(c ^ buf[i]!) & 0xff]! ^ (c >>> 8)
    return (c ^ 0xffffffff) >>> 0
  }
  const chunk = (type: string, data: Buffer): Buffer => {
    const len = Buffer.alloc(4)
    len.writeUInt32BE(data.length, 0)
    const t = Buffer.from(type, 'ascii')
    const crcBuf = Buffer.alloc(4)
    crcBuf.writeUInt32BE(crc32(Buffer.concat([t, data])), 0)
    return Buffer.concat([len, t, data, crcBuf])
  }
  const sig = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])
  const ihdr = Buffer.alloc(13)
  ihdr.writeUInt32BE(width, 0)
  ihdr.writeUInt32BE(height, 4)
  ihdr[8] = 8
  ihdr[9] = 2
  const raw = Buffer.alloc(height * (1 + width * 3), 0x40)
  for (let y = 0; y < height; y++) raw[y * (1 + width * 3)] = 0
  return Buffer.concat([
    sig,
    chunk('IHDR', ihdr),
    chunk('IDAT', deflateSync(raw)),
    chunk('IEND', Buffer.alloc(0)),
  ]).toString('base64')
}

async function getFreePort(): Promise<number> {
  return new Promise((resolvePort, reject) => {
    const srv = createServer()
    srv.listen(0, '127.0.0.1', () => {
      const addr = srv.address()
      if (!addr || typeof addr === 'string') {
        srv.close()
        reject(new Error('Failed to allocate port'))
        return
      }
      const { port } = addr
      srv.close(() => resolvePort(port))
    })
    srv.on('error', reject)
  })
}

function parseToolJson(result: unknown): Record<string, unknown> {
  const items = (result as { content?: Array<{ type: string; text?: string }> }).content ?? []
  const textItem = items.find((c) => c.type === 'text')
  if (!textItem?.text) throw new Error('Expected JSON text tool response')
  return JSON.parse(textItem.text) as Record<string, unknown>
}

// ---------------------------------------------------------------------------
// Simulated PowerPoint Add-in (in-memory deck state matching addin/app.js)
// ---------------------------------------------------------------------------

interface SimShape {
  id: string
  name: string
  type: string
  left: number
  top: number
  width: number
  height: number
  fillColor: string | null
  fillType: string
  text: string | null
  font: { size?: number; bold?: boolean; italic?: boolean; color?: string; name?: string } | null
}

interface SimSlide {
  id: string
  layoutName: string
  bgColor: string | null
  shapes: SimShape[]
}

function connectSimulatedAddin(
  bridgePort: number,
  documentUrl: string,
): Promise<{ ws: WebSocket; slides: SimSlide[] }> {
  return new Promise((resolveConn, reject) => {
    let nextSlideNum = 2
    let nextShapeNum = 10
    const pngBase64 = makeValidPngBase64(32, 18)

    const slides: SimSlide[] = [
      {
        id: 'slide-1',
        layoutName: 'Title Slide',
        bgColor: '#FFFFFF',
        shapes: [
          {
            id: 'shape-1',
            name: 'Title 1',
            type: 'TextBox',
            left: 60,
            top: 80,
            width: 840,
            height: 60,
            fillColor: null,
            fillType: 'none',
            text: 'Initial Live Deck',
            font: { size: 32, bold: true, color: '#0F172A', name: 'Calibri' },
          },
        ],
      },
    ]

    const ws = new WebSocket(`ws://127.0.0.1:${bridgePort}`, {
      headers: { Origin: `http://localhost:${bridgePort}` },
    })

    ws.on('open', () => {
      ws.send(JSON.stringify({ type: 'ready', documentUrl }))
      setTimeout(() => resolveConn({ ws, slides }), 100)
    })

    ws.on('error', reject)

    ws.on('message', (raw) => {
      const msg = JSON.parse(raw.toString()) as {
        type: string
        id: string
        action: string
        params: Record<string, unknown>
      }
      if (msg.type !== 'command') return

      if (msg.action === 'getCapabilities') {
        ws.send(
          JSON.stringify({
            type: 'response',
            id: msg.id,
            data: {
              PowerPointApi_1_1: true,
              PowerPointApi_1_8: true,
              PowerPointApi_1_10: true,
              SharedRuntime: true,
            },
          }),
        )
        return
      }

      if (msg.action === 'executeBatch') {
        const ops = (msg.params.ops ?? []) as Array<Record<string, unknown>>
        const initialIds = slides.map((s) => s.id)
        let lastCreatedId: string | null = null
        const completed: Array<Record<string, unknown>> = []
        let failed: Record<string, unknown> | null = null
        const unattempted: number[] = []

        const findSlide = (slideNum?: unknown, slideId?: unknown): SimSlide => {
          let tid = typeof slideId === 'string' ? slideId : undefined
          if (tid === '$lastCreated') tid = lastCreatedId ?? undefined
          if (!tid && typeof slideNum === 'number') tid = initialIds[slideNum - 1]
          const found = slides.find((s) => s.id === tid)
          if (!found) throw new Error(`Slide not found (${String(slideNum ?? slideId)})`)
          return found
        }

        for (let i = 0; i < ops.length; i++) {
          const op = ops[i]!
          try {
            if (op.op === 'addSlide') {
              const id = `slide-${nextSlideNum++}`
              slides.push({ id, layoutName: 'Blank', bgColor: '#FFFFFF', shapes: [] })
              lastCreatedId = id
              completed.push({ index: i, op: op.op, slideId: id, slideCount: slides.length })
            } else if (op.op === 'setBackground') {
              const s = findSlide(op.slide, op.slideId)
              s.bgColor = String(op.color)
              completed.push({ index: i, op: op.op, color: s.bgColor })
            } else if (op.op === 'addTextBox' || op.op === 'addShape') {
              const s = findSlide(op.slide, op.slideId)
              const id = `shape-${nextShapeNum++}`
              s.shapes.push({
                id,
                name: String(op.name ?? id),
                type: op.op === 'addTextBox' ? 'TextBox' : 'GeometricShape',
                left: Number(op.left),
                top: Number(op.top),
                width: Number(op.width),
                height: Number(op.height),
                fillColor: typeof op.fill === 'string' ? op.fill : null,
                fillType: typeof op.fill === 'string' ? 'solid' : 'none',
                text: typeof op.text === 'string' ? op.text : null,
                font: (op.font as SimShape['font']) ?? null,
              })
              completed.push({ index: i, op: op.op, shapeId: id })
            } else if (op.op === 'setText') {
              const s = findSlide(op.slide, op.slideId)
              const sh = s.shapes.find((x) => x.id === op.shapeId)
              if (!sh) throw new Error(`Shape "${String(op.shapeId)}" not found`)
              sh.text = String(op.text)
              if (op.font) sh.font = { ...(sh.font ?? {}), ...(op.font as SimShape['font']) }
              completed.push({ index: i, op: op.op, shapeId: sh.id })
            } else if (op.op === 'deleteShapes') {
              const s = findSlide(op.slide, op.slideId)
              const ids = (op.shapeIds ?? []) as string[]
              const missing = ids.filter((id) => !s.shapes.some((x) => x.id === id))
              if (missing.length > 0) throw new Error(`Shape(s) not found before delete: ${missing.join(', ')}`)
              s.shapes = s.shapes.filter((x) => !ids.includes(x.id))
              completed.push({ index: i, op: op.op, deletedShapeIds: ids })
            } else {
              completed.push({ index: i, op: op.op })
            }
          } catch (err) {
            failed = { index: i, op: op.op, message: err instanceof Error ? err.message : String(err) }
            for (let r = i + 1; r < ops.length; r++) unattempted.push(r)
            break
          }
        }

        ws.send(JSON.stringify({ type: 'response', id: msg.id, data: { completed, failed, unattempted } }))
        return
      }

      if (msg.action === 'executeCode') {
        const code = String(msg.params.code ?? '')
        if (code.includes('getImageAsBase64')) {
          ws.send(JSON.stringify({ type: 'response', id: msg.id, data: pngBase64 }))
          return
        }
        // LIVE_READ_DECK_CODE
        ws.send(
          JSON.stringify({
            type: 'response',
            id: msg.id,
            data: {
              slideWidth: 960,
              slideHeight: 540,
              layouts: [{ index: 0, masterIndex: 0, layoutIndexInMaster: 0, name: 'Title Slide' }],
              slides: slides.map((s, idx) => ({
                slide: idx + 1,
                id: s.id,
                layoutName: s.layoutName,
                bgColor: s.bgColor,
                shapes: s.shapes.map((sh, z) => ({ ...sh, zOrder: z })),
              })),
            },
          }),
        )
        return
      }

      ws.send(JSON.stringify({ type: 'error', id: msg.id, error: { message: `Unknown action ${msg.action}` } }))
    })
  })
}

// ---------------------------------------------------------------------------
// Suite 1: Compose + SDK + Offline Golden Deck + LibreOffice + Closed-Loop Gate
// ---------------------------------------------------------------------------

describe('v2 E2E Suite 1: compose, SDK, offline golden deck, LibreOffice render, closed-loop verdict & patch invalidation', () => {
  it('compiles typed deck SDK scripts, enforces caps, and serves compact .d.ts slices', () => {
    const plan = compileDeckSdkScript(`
      const s = deck.addSlide().setBackground('#FFFFFF');
      const cells = deck.layoutGrid({ left: 48, top: 120, width: 864, height: 340, cols: 2, rows: 1, gapX: 24 });
      s.addText('Roadmap Overview', { left: 48, top: 48, width: 864, height: 48, font: { size: 28, bold: true, color: '#0F172A' } });
      s.addCard({ ...cells[0], title: 'Q1 Foundation', body: 'IR + deterministic quality engine.' });
      s.addCard({ ...cells[1], title: 'Q2 Scale', body: '7-tool MCP surface + daemon.' });
      return { cardCount: cells.length };
    `)
    expect(plan.ops.length).toBeGreaterThanOrEqual(8)
    expect(plan.result).toEqual({ cardCount: 2 })
    expect(plan.ops[0]?.op).toBe('addSlide')

    // Enforces maxCommands cap
    expect(() =>
      compileDeckSdkScript(
        `const s = deck.slide(1); for (let i = 0; i < 15; i++) s.addText('x', { left: 48, top: 48, width: 100, height: 30 });`,
        { maxCommands: 5 },
      ),
    ).toThrow(/MAX_COMMANDS_EXCEEDED/)

    const ref = getSdkReference('all')
    expect(ref.dts).toContain('layoutGrid')
    expect(ref.dts).toContain('addCard')
    expect(ref.dts.length).toBeLessThan(2_500)
  })

  it('composes clean accessible slides, passes Tier-1 + LibreOffice + cross-family visual gate, and invalidates on patchDeck', async () => {
    const workDir = makeTempDir('ppt-v2-e2e-offline-')
    const cacheDir = join(workDir, 'render-cache')
    mkdirSync(cacheDir, { recursive: true, mode: 0o700 })

    // Compose 4 templates (also testing constraint kernel contrast auto-fix on slide 1)
    const s1 = composeSlide({
      template: 'title',
      content: { title: 'PowerPoint MCP v2', subtitle: 'Autonomous quality-gated presentation engine' },
      themeOverride: { background: '#FFFFFF', text: '#EEEEEE' }, // Intentionally unreadable light-on-light -> auto-fixed!
    })
    expect(s1.constraintsApplied.some((c) => c.startsWith('contrast_adjusted'))).toBe(true)

    const s2 = composeSlide({
      template: 'card-grid',
      content: {
        eyebrow: 'Architecture',
        title: 'Three Core Pillars',
        cards: [
          { title: 'Shared IR', body: 'Normalized DeckModel across live and offline decks.' },
          { title: 'Closed-Loop Gate', body: 'Tier-1 linters + cross-family visual review.' },
          { title: 'Zero-Friction Start', body: 'Bundled STDIO CLI + shared bridge daemon.' },
        ],
      },
    })

    const s3 = composeSlide({
      template: 'stat-panel',
      content: {
        title: 'Measured Impact',
        stats: [
          { value: '7', label: 'Orthogonal Tools', detail: 'Down from 26 overlapping tools' },
          { value: '100%', label: 'Pure JSON', detail: 'Typed errors & 1-based slide indices' },
          { value: '0', label: 'Runtime Deps', detail: 'Single bundled dist/index.cjs' },
        ],
      },
    })

    const s4 = composeSlide({
      template: 'two-column',
      content: {
        title: 'Live vs Offline',
        leftColumn: { heading: 'Live PowerPoint', bullets: ['1 round-trip batch edits', 'Revision CAS guard'] },
        rightColumn: { heading: 'Offline .pptx', bullets: ['Headless CI checks', 'Safe atomic deck patcher'] },
      },
    })

    const pptxPath = join(workDir, 'golden-composed.pptx')
    const pptxBuf = await buildSyntheticPptx({
      slides: [s1.syntheticSlide, s2.syntheticSlide, s3.syntheticSlide, s4.syntheticSlide],
    })
    writeFileSync(pptxPath, pptxBuf)

    // Wire real MCP Client <-> Server over InMemoryTransport
    const pool = new ConnectionPool()
    const bridge = new InProcessBridgeClient(pool)
    const verdictStore = new VerdictStore()
    const server = new McpServer({ name: 'powerpoint-mcp', version: '2.0.0-test' })
    registerV2Tools(server, {
      bridge,
      serverVersion: '2.0.0-test',
      transportMode: 'in-memory',
      verdictStore,
      renderCacheDir: cacheDir,
    })

    const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair()
    const client = new Client({ name: 'test-e2e-client', version: '1.0.0' })
    await Promise.all([server.connect(serverTransport), client.connect(clientTransport)])

    // Verify exact 7 tools + annotations
    const listRes = await client.listTools()
    expect(listRes.tools.map((t) => t.name)).toEqual([...V2_TOOL_NAMES])
    expect(listRes.tools.find((t) => t.name === 'deck_status')?.annotations?.readOnlyHint).toBe(true)

    // 1. deck_read summary + slide + xml + sdk
    const summary = parseToolJson(
      await client.callTool({ name: 'deck_read', arguments: { view: 'summary', target: { filePath: pptxPath } } }),
    )
    expect(summary.slideCount).toBe(4)

    const search = parseToolJson(
      await client.callTool({
        name: 'deck_read',
        arguments: { view: 'search', target: { filePath: pptxPath }, query: 'Closed-Loop' },
      }),
    )
    expect(Number(search.matchCount)).toBeGreaterThanOrEqual(1)

    // 2. Target capability matrix enforcement (filePath rejected by deck_edit/deck_exec)
    const editOfflineErr = await client.callTool({
      name: 'deck_edit',
      arguments: { target: { filePath: pptxPath }, ops: [{ op: 'addSlide' }] },
    })
    expect(editOfflineErr.isError).toBe(true)
    expect(parseToolJson(editOfflineErr).code).toBe('UNSUPPORTED_TARGET_OP')

    // 3. deck_check Tier-1 -> 0 errors & 0 warnings on composed deck!
    const loVersion = await detectLibreOfficeVersion()
    const checkRes = parseToolJson(
      await client.callTool({
        name: 'deck_check',
        arguments: {
          mode: 'check',
          target: { filePath: pptxPath },
          includeVisualBundle: Boolean(loVersion),
          authorModelFamily: 'gemini',
        },
      }),
    )
    const tier1 = checkRes.tier1 as { passed: boolean; errorCount: number; warningCount: number }
    expect(tier1.passed).toBe(true)
    expect(tier1.errorCount).toBe(0)
    expect(tier1.warningCount).toBe(0)

    if (loVersion) {
      const bundle = checkRes.visualReviewBundle as {
        bundleId: string
        deckRevision: string
        images: Array<{ slide: number; path: string; annotatedPath?: string }>
      }
      expect(bundle.images).toHaveLength(4)
      for (const img of bundle.images) {
        expect(existsSync(img.path)).toBe(true)
        expect(isValidPngBuffer(readFileSync(img.path))).toBe(true)
        expect(img.annotatedPath && existsSync(img.annotatedPath)).toBe(true)
      }

      const passingCriteria = DEFAULT_VISUAL_RUBRIC.map((r) => ({
        id: r.id,
        passed: true,
        evidence: 'Verified clean layout and contrast.',
      }))

      // Same-family review MUST be rejected
      const sameFam = await client.callTool({
        name: 'deck_check',
        arguments: {
          mode: 'submitVerdict',
          target: { filePath: pptxPath },
          verdict: {
            bundleId: bundle.bundleId,
            deckRevision: bundle.deckRevision,
            authorModelFamily: 'gemini',
            reviewerModelFamily: 'gemini',
            criteria: passingCriteria,
          },
        },
      })
      expect(sameFam.isError).toBe(true)
      expect(parseToolJson(sameFam).code).toBe('SAME_FAMILY_REVIEW_REJECTED')

      // Cross-family review PASSES
      const crossFam = parseToolJson(
        await client.callTool({
          name: 'deck_check',
          arguments: {
            mode: 'submitVerdict',
            target: { filePath: pptxPath },
            verdict: {
              bundleId: bundle.bundleId,
              deckRevision: bundle.deckRevision,
              authorModelFamily: 'gemini',
              reviewerModelFamily: 'openai',
              criteria: passingCriteria,
            },
          },
        }),
      )
      expect(crossFam.gateStatus).toBe('PASS')

      // Mutating theme via deck_assets(patchDeck) invalidates verdict & changes revision
      const patched = parseToolJson(
        await client.callTool({
          name: 'deck_assets',
          arguments: {
            action: 'patchDeck',
            filePath: pptxPath,
            inPlace: true,
            ops: [{ op: 'setThemeColors', colors: { accent1: '#DC2626' } }],
          },
        }),
      )
      expect(patched.ok).toBe(true)
      expect(patched.newRevision).not.toBe(bundle.deckRevision)

      const afterPatch = parseToolJson(
        await client.callTool({
          name: 'deck_check',
          arguments: { mode: 'check', target: { filePath: pptxPath } },
        }),
      )
      expect(afterPatch.currentVerdict).toBeNull()
    }

    await client.close()
  }, 45_000)
})

// ---------------------------------------------------------------------------
// Suite 2: Real Detached Daemon + Multi-Client STDIO MCP + Simulated Add-in
// ---------------------------------------------------------------------------

describe('v2 E2E Suite 2: real detached daemon, multi-client STDIO MCP & simulated add-in', () => {
  it('auto-spawns one shared daemon across two concurrent STDIO clients, runs all 7 tools, and survives client-1 exit', async () => {
    expect(existsSync(DIST_CJS)).toBe(true)
    const runtimeDir = makeTempDir('ppt-v2-daemon-e2e-')
    const renderCacheDir = join(runtimeDir, 'renders')
    mkdirSync(renderCacheDir, { recursive: true, mode: 0o700 })
    const bridgePort = await getFreePort()

    const sharedEnv: Record<string, string> = {
      ...Object.fromEntries(
        Object.entries(process.env).filter(([, v]) => typeof v === 'string') as Array<[string, string]>,
      ),
      POWERPOINT_MCP_RUNTIME_DIR: runtimeDir,
      POWERPOINT_MCP_RENDER_CACHE_DIR: renderCacheDir,
      BRIDGE_PORT: String(bridgePort),
      BRIDGE_TLS: '0',
    }

    const transport1 = new StdioClientTransport({
      command: process.execPath,
      args: [DIST_CJS, '--stdio', '--bridge'],
      env: sharedEnv,
      stderr: 'pipe',
    })
    const transport2 = new StdioClientTransport({
      command: process.execPath,
      args: [DIST_CJS, '--stdio', '--bridge'],
      env: sharedEnv,
      stderr: 'pipe',
    })
    const client1 = new Client({ name: 'e2e-stdio-1', version: '1.0.0' })
    const client2 = new Client({ name: 'e2e-stdio-2', version: '1.0.0' })

    let simWs: WebSocket | null = null
    try {
      // Launch both STDIO clients concurrently to exercise single-winner atomic daemon spawn
      await Promise.all([client1.connect(transport1), client2.connect(transport2)])

      const [tools1, status1, status2] = await Promise.all([
        client1.listTools(),
        client1.callTool({ name: 'deck_status', arguments: { probeCapabilities: false } }),
        client2.callTool({ name: 'deck_status', arguments: { probeCapabilities: false } }),
      ])

      expect(tools1.tools.map((t) => t.name)).toEqual([...V2_TOOL_NAMES])

      const s1Json = parseToolJson(status1)
      const s2Json = parseToolJson(status2)
      const layers1 = s1Json.layers as Array<{ layer: string; status: string; detail: string }>
      const layers2 = s2Json.layers as Array<{ layer: string; status: string; detail: string }>
      expect(layers1.map((l) => l.layer)).toEqual(['server', 'daemon', 'addin', 'powerpoint', 'deck'])
      // Both clients attached to the EXACT same shared daemon PID!
      expect(layers1[1]?.detail).toBe(layers2[1]?.detail)
      expect(layers1[1]?.status).toBe('ok')

      // Connect simulated PowerPoint add-in to the shared daemon
      const sim = await connectSimulatedAddin(bridgePort, '/tmp/e2e-live-deck.pptx')
      simWs = sim.ws

      // Verify all 5 layers are now healthy
      const liveStatus = parseToolJson(await client1.callTool({ name: 'deck_status', arguments: {} }))
      expect(liveStatus.healthy).toBe(true)
      const presentations = liveStatus.presentations as Array<{ presentationId: string; revision: number }>
      expect(presentations).toHaveLength(1)
      const presId = presentations[0]!.presentationId

      // Reject live-unsupported deck-level ops loudly (UNSUPPORTED_LIVE_OP)
      const unsupportedLive = await client1.callTool({
        name: 'deck_edit',
        arguments: { target: { presentationId: presId }, ops: [{ op: 'hideSlide', slide: 1 }] },
      })
      expect(unsupportedLive.isError).toBe(true)
      expect(parseToolJson(unsupportedLive).code).toBe('UNSUPPORTED_LIVE_OP')

      // Compose a clean card-grid slide via deck_edit
      const composeRes = parseToolJson(
        await client1.callTool({
          name: 'deck_edit',
          arguments: {
            target: { presentationId: presId },
            expectedRevision: 0,
            ops: [
              {
                op: 'compose',
                template: 'card-grid',
                content: {
                  title: 'Live Composed Slide',
                  cards: [
                    { title: 'Alpha', body: 'First live card.' },
                    { title: 'Beta', body: 'Second live card.' },
                  ],
                },
              },
            ],
          },
        }),
      )
      expect(composeRes.ok).toBe(true)
      expect(composeRes.numericRevision).toBe(1)

      // Stale expectedRevision MUST fail with STALE_REVISION
      const staleRes = await client1.callTool({
        name: 'deck_edit',
        arguments: {
          target: { presentationId: presId },
          expectedRevision: 0,
          ops: [{ op: 'addSlide' }],
        },
      })
      expect(staleRes.isError).toBe(true)
      expect(parseToolJson(staleRes).code).toBe('STALE_REVISION')

      // Partial batch failure reports completed + failed + unattempted cleanly
      const partialRes = parseToolJson(
        await client1.callTool({
          name: 'deck_edit',
          arguments: {
            target: { presentationId: presId },
            skipLint: true,
            ops: [
              { op: 'setText', slide: 1, shapeId: 'shape-1', text: 'Updated Title' },
              { op: 'setText', slide: 1, shapeId: 'nonexistent-shape', text: 'Boom' },
              { op: 'addSlide' },
            ],
          },
        }),
      )
      expect(partialRes.ok).toBe(false)
      expect((partialRes.completed as unknown[]).length).toBe(1)
      expect((partialRes.failed as { index: number }).index).toBe(1)
      expect(partialRes.unattempted).toEqual([2])

      // deck_exec typed SDK executes in 1 round-trip; rawOfficeJs rejected by default
      const rawDisabled = await client1.callTool({
        name: 'deck_exec',
        arguments: { script: 'return 1', rawOfficeJs: true },
      })
      expect(rawDisabled.isError).toBe(true)
      expect(parseToolJson(rawDisabled).code).toBe('RAW_OFFICEJS_DISABLED')

      const execRes = parseToolJson(
        await client1.callTool({
          name: 'deck_exec',
          arguments: {
            target: { presentationId: presId },
            script: `
              const s = deck.addSlide().setBackground('#FFFFFF');
              s.addText('SDK Generated Slide', { left: 48, top: 48, width: 864, height: 48, font: { size: 28, bold: true, color: '#0F172A' } });
              return { ok: true };
            `,
          },
        }),
      )
      expect(execRes.ok).toBe(true)
      expect(execRes.result).toEqual({ ok: true })

      // Live deck_render writes valid PNG + annotated SVG
      const renderRes = parseToolJson(
        await client1.callTool({
          name: 'deck_render',
          arguments: { target: { presentationId: presId }, slides: [1], annotate: true },
        }),
      )
      const renderedImgs = renderRes.images as Array<{ path: string; annotatedPath?: string }>
      expect(renderedImgs).toHaveLength(1)
      expect(isValidPngBuffer(readFileSync(renderedImgs[0]!.path))).toBe(true)
      expect(renderedImgs[0]!.annotatedPath && existsSync(renderedImgs[0]!.annotatedPath)).toBe(true)

      // Close Client #1 -> Client #2 MUST keep working with the live PowerPoint connection!
      await client1.close()

      const c2Read = parseToolJson(
        await client2.callTool({
          name: 'deck_read',
          arguments: { view: 'summary', target: { presentationId: presId } },
        }),
      )
      expect(Number(c2Read.slideCount)).toBe(3)

      // CLI --daemon-status & --daemon-stop lifecycle
      const statusOut = execFileSync(process.execPath, [DIST_CJS, '--daemon-status'], {
        env: sharedEnv,
        encoding: 'utf8',
      })
      expect(JSON.parse(statusOut).running).toBe(true)
    } finally {
      try {
        simWs?.close()
      } catch {}
      try {
        await client1.close()
      } catch {}
      try {
        await client2.close()
      } catch {}
      try {
        execFileSync(process.execPath, [DIST_CJS, '--daemon-stop'], { env: sharedEnv, stdio: 'ignore' })
      } catch {}
    }
  }, 30_000)
})

// ---------------------------------------------------------------------------
// Suite 3: Clean-Room Zero-node_modules Bundle Smoke Test
// ---------------------------------------------------------------------------

describe('v2 E2E Suite 3: clean-room zero-node_modules bundle smoke test', () => {
  it('runs dist/index.cjs --stdio from an isolated /tmp directory with ZERO node_modules anywhere in its ancestor tree', async () => {
    expect(existsSync(DIST_CJS)).toBe(true)
    const cleanDir = makeTempDir('ppt-v2-cleanroom-')
    const runtimeDir = join(cleanDir, 'rt')
    mkdirSync(join(cleanDir, 'dist'), { recursive: true })
    cpSync(DIST_CJS, join(cleanDir, 'dist', 'index.cjs'))
    cpSync(ADDIN_DIR, join(cleanDir, 'addin'), { recursive: true })
    cpSync(PKG_JSON, join(cleanDir, 'package.json'))

    const transport = new StdioClientTransport({
      command: process.execPath,
      args: [join(cleanDir, 'dist', 'index.cjs'), '--stdio'],
      cwd: cleanDir,
      env: {
        PATH: process.env.PATH ?? '/usr/bin:/bin',
        HOME: cleanDir,
        POWERPOINT_MCP_RUNTIME_DIR: runtimeDir,
      },
      stderr: 'pipe',
    })
    const client = new Client({ name: 'cleanroom-client', version: '1.0.0' })
    try {
      await client.connect(transport)
      const list = await client.listTools()
      expect(list.tools.map((t) => t.name)).toEqual([...V2_TOOL_NAMES])

      const status = parseToolJson(await client.callTool({ name: 'deck_status', arguments: {} }))
      const layers = status.layers as Array<{ layer: string }>
      expect(layers.map((l) => l.layer)).toEqual(['server', 'daemon', 'addin', 'powerpoint', 'deck'])
    } finally {
      await client.close()
    }
  }, 15_000)
})
