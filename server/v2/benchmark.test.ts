import { mkdtempSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { deflateSync } from 'node:zlib'
import { Client } from '@modelcontextprotocol/sdk/client/index.js'
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js'
import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js'
import { describe, expect, it } from 'vitest'
import type { WebSocket } from 'ws'
import { ConnectionPool } from '../bridge.ts'
import { registerTools } from '../tools.ts'
import { InProcessBridgeClient } from './daemon.ts'
import { buildSyntheticPptx } from './offline-extractor.ts'
import { DEFAULT_VISUAL_RUBRIC } from './quality-engine.ts'
import { registerV2Tools } from './tools.ts'

// ---------------------------------------------------------------------------
// Measured Benchmark (V7 / P2-17): v0.6 (27-tool) vs v2 (7-tool)
// Actually EXECUTES an equivalent 10-slide build + 3-slide revision workflow
// against BOTH MCP servers over real InMemoryTransport and measures:
//   1. Exact `tools/list` schema bytes & estimated tokens (~4 bytes/token).
//   2. Exact serialized MCP request + response text bytes across every executed
//      tool call in both workflows (zero hardcoded payload guesses).
//   3. Exact tool-call turn counts and inline image counts (with external
//      visual-review image cost reported explicitly alongside).
// ---------------------------------------------------------------------------

function estTokens(bytes: number): number {
  return Math.ceil(bytes / 4)
}

function makePngBase64(width = 64, height = 36): string {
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
  const raw = Buffer.alloc(height * (1 + width * 3), 0x60)
  for (let y = 0; y < height; y++) raw[y * (1 + width * 3)] = 0
  return Buffer.concat([
    sig,
    chunk('IHDR', ihdr),
    chunk('IDAT', deflateSync(raw)),
    chunk('IEND', Buffer.alloc(0)),
  ]).toString('base64')
}

interface BenchSlideState {
  id: string
  bgColor: string
  shapes: Array<{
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
    font: { size?: number; bold?: boolean; color?: string; name?: string } | null
  }>
}

function attachMockLivePool(pool: ConnectionPool, pptxFilePath: string): { slides: BenchSlideState[] } {
  const pngB64 = makePngBase64(64, 36)
  let nextSlideId = 2
  let nextShapeId = 10
  const slides: BenchSlideState[] = [
    {
      id: 'slide-1',
      bgColor: '#FFFFFF',
      shapes: [
        {
          id: 'shape-1',
          name: 'Title 1',
          type: 'TextBox',
          left: 48,
          top: 48,
          width: 864,
          height: 54,
          fillColor: null,
          fillType: 'none',
          text: 'Initial Slide',
          font: { size: 32, bold: true, color: '#000000', name: 'Calibri' },
        },
      ],
    },
  ]

  const fakeWs = {
    readyState: 1,
    send: (raw: string) => {
      const msg = JSON.parse(raw) as { id: string; action: string; params: Record<string, unknown> }
      if (msg.action === 'getCapabilities') {
        pool.handleResponse(msg.id, 'response', { PowerPointApi_1_8: true, PowerPointApi_1_10: true })
        return
      }
      if (msg.action === 'executeBatch') {
        const ops = (msg.params.ops ?? []) as Array<Record<string, unknown>>
        const initialIds = slides.map((s) => s.id)
        const createdMap = new Map<string, string>()
        let lastCreated: string | null = null
        const completed: Array<Record<string, unknown>> = []
        const resolveSlide = (op: Record<string, unknown>) => {
          let tid = typeof op.slideId === 'string' ? op.slideId : undefined
          if (tid === '$lastCreated') tid = lastCreated ?? undefined
          else if (tid && createdMap.has(tid)) tid = createdMap.get(tid)
          if (!tid && typeof op.slide === 'number') tid = initialIds[op.slide - 1]
          return slides.find((s) => s.id === tid) ?? slides[0]!
        }
        for (let i = 0; i < ops.length; i++) {
          const op = ops[i]!
          if (op.op === 'addSlide') {
            const id = `slide-${nextSlideId++}`
            slides.push({ id, bgColor: '#FFFFFF', shapes: [] })
            lastCreated = id
            if (typeof op.refId === 'string') createdMap.set(op.refId, id)
            completed.push({ index: i, op: op.op, slideId: id, slideCount: slides.length })
          } else if (op.op === 'setBackground') {
            const s = resolveSlide(op)
            s.bgColor = String(op.color)
            completed.push({ index: i, op: op.op, color: s.bgColor })
          } else if (op.op === 'addTextBox' || op.op === 'addShape') {
            const s = resolveSlide(op)
            const id = `shape-${nextShapeId++}`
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
              font: (op.font as BenchSlideState['shapes'][number]['font']) ?? null,
            })
            completed.push({ index: i, op: op.op, shapeId: id })
          } else if (op.op === 'setText') {
            const s = resolveSlide(op)
            const sh = s.shapes.find((x) => x.id === op.shapeId) ?? s.shapes[0]
            if (sh) sh.text = String(op.text)
            completed.push({ index: i, op: op.op, shapeId: sh?.id ?? String(op.shapeId) })
          } else {
            completed.push({ index: i, op: op.op })
          }
        }
        pool.handleResponse(msg.id, 'response', { completed, failed: null, unattempted: [] })
        return
      }

      if (msg.action === 'executeCode') {
        const code = String(msg.params.code ?? '')
        if (code.includes('outSlides')) {
          pool.handleResponse(msg.id, 'response', {
            slideWidth: 960,
            slideHeight: 540,
            layouts: [{ index: 0, masterIndex: 0, layoutIndexInMaster: 0, name: 'Blank' }],
            slides: slides.map((s, idx) => ({
              slide: idx + 1,
              id: s.id,
              layoutName: 'Blank',
              bgColor: s.bgColor,
              bgFillType: 'solid',
              shapes: s.shapes.map((sh, z) => ({ ...sh, rotation: 0, zOrder: z })),
            })),
          })
          return
        }
        if (code.includes('slides.items.map((s) => String(s.id))')) {
          pool.handleResponse(
            msg.id,
            'response',
            slides.map((s) => s.id),
          )
          return
        }
        if (code.includes('getFileAsync')) {
          pool.handleResponse(msg.id, 'response', { supported: false })
          return
        }
        if (code.includes('getImageAsBase64')) {
          if (code.includes('slideId: slide.id')) {
            pool.handleResponse(msg.id, 'response', {
              base64: pngB64,
              slideIndex: 0,
              slideId: slides[0]?.id ?? 'slide-1',
            })
          } else {
            pool.handleResponse(msg.id, 'response', pngB64)
          }
          return
        }
        if (
          code.includes('slideWidth') &&
          !code.includes('outSlides') &&
          !code.includes('requestedIndices') &&
          !code.includes('slides.load')
        ) {
          pool.handleResponse(msg.id, 'response', { slideWidth: 960, slideHeight: 540 })
          return
        }
        // P2-D: Execute real legacy Office.js code against a faithful mock PowerPoint context so
        // BOTH v0.6 and v2 actually create the exact requested titles, cards, bullets, and text revisions!
        type BenchShapeState = BenchSlideState['shapes'][number]
        const wrapShape = (sh: BenchShapeState) => ({
          get id() {
            return sh.id
          },
          get name() {
            return sh.name
          },
          set name(v: string) {
            sh.name = v
          },
          get type() {
            return sh.type
          },
          get left() {
            return sh.left
          },
          set left(v: number) {
            sh.left = v
          },
          get top() {
            return sh.top
          },
          set top(v: number) {
            sh.top = v
          },
          get width() {
            return sh.width
          },
          set width(v: number) {
            sh.width = v
          },
          get height() {
            return sh.height
          },
          set height(v: number) {
            sh.height = v
          },
          fill: {
            get type() {
              return sh.fillType
            },
            get foregroundColor() {
              return sh.fillColor
            },
            setSolidColor(c: string) {
              sh.fillType = 'solid'
              sh.fillColor = c
            },
            clear() {
              sh.fillType = 'none'
              sh.fillColor = null
            },
            load() {},
          },
          lineFormat: { visible: false, color: '#000000', weight: 1, load() {} },
          textFrame: {
            hasText: Boolean(sh.text),
            textRange: {
              get text() {
                return sh.text ?? ''
              },
              set text(v: string) {
                sh.text = v
              },
              font: {
                get size() {
                  return sh.font?.size ?? 16
                },
                set size(v: number) {
                  sh.font = { ...(sh.font ?? {}), size: v }
                },
                get color() {
                  return sh.font?.color ?? '#000000'
                },
                set color(v: string) {
                  sh.font = { ...(sh.font ?? {}), color: v }
                },
                get name() {
                  return sh.font?.name ?? 'Calibri'
                },
                set name(v: string) {
                  sh.font = { ...(sh.font ?? {}), name: v }
                },
                get bold() {
                  return sh.font?.bold ?? false
                },
                set bold(v: boolean) {
                  sh.font = { ...(sh.font ?? {}), bold: v }
                },
                load() {},
              },
              load() {},
            },
            load() {},
          },
          load() {},
        })

        const wrapSlide = (s: BenchSlideState) => ({
          get id() {
            return s.id
          },
          layout: { name: 'Blank', load() {} },
          shapes: {
            get items() {
              return s.shapes.map(wrapShape)
            },
            getCount() {
              return { value: s.shapes.length }
            },
            addTextBox(text: string, geom?: { left?: number; top?: number; width?: number; height?: number }) {
              const sh: BenchShapeState = {
                id: `shape-${nextShapeId++}`,
                name: 'TextBox',
                type: 'TextBox',
                left: geom?.left ?? 48,
                top: geom?.top ?? 48,
                width: geom?.width ?? 400,
                height: geom?.height ?? 48,
                fillColor: null,
                fillType: 'none',
                text,
                font: { size: 16, bold: false, color: '#000000', name: 'Calibri' },
              }
              s.shapes.push(sh)
              return wrapShape(sh)
            },
            addGeometricShape(
              _shapeType: string,
              geom?: { left?: number; top?: number; width?: number; height?: number },
            ) {
              const sh: BenchShapeState = {
                id: `shape-${nextShapeId++}`,
                name: 'Rectangle',
                type: 'GeometricShape',
                left: geom?.left ?? 48,
                top: geom?.top ?? 120,
                width: geom?.width ?? 200,
                height: geom?.height ?? 100,
                fillColor: '#FFFFFF',
                fillType: 'solid',
                text: null,
                font: null,
              }
              s.shapes.push(sh)
              return wrapShape(sh)
            },
            load() {},
          },
          load() {},
        })

        const mockContext = {
          presentation: {
            title: 'Benchmark Deck',
            pageSetup: { slideWidth: 960, slideHeight: 540, load() {} },
            slides: {
              get items() {
                return slides.map(wrapSlide)
              },
              getCount() {
                return { value: slides.length }
              },
              getItemAt(idx: number) {
                return wrapSlide(slides[idx]!)
              },
              add() {
                const s: BenchSlideState = { id: `slide-${nextSlideId++}`, bgColor: '#FFFFFF', shapes: [] }
                slides.push(s)
                return wrapSlide(s)
              },
              load() {},
            },
            slideMasters: {
              items: [{ name: 'Default', layouts: { items: [{ name: 'Blank' }], load() {} }, load() {} }],
              load() {},
            },
            load() {},
          },
          async sync() {},
        }

        const AsyncFn = Object.getPrototypeOf(async () => {}).constructor as new (
          ...args: string[]
        ) => (ctx: unknown) => Promise<unknown>
        void new AsyncFn('context', code)(mockContext)
          .then((result) => {
            pool.handleResponse(
              msg.id,
              'response',
              result === undefined ? { ok: true, slideCount: slides.length } : result,
            )
          })
          .catch((err: unknown) => {
            pool.handleResponse(msg.id, 'error', err instanceof Error ? err.message : String(err))
          })
      }
    },
  } as unknown as WebSocket

  pool.add('bench-deck', {
    ws: fakeWs,
    ready: true,
    presentationId: 'bench-deck',
    filePath: pptxFilePath,
  })
  return { slides }
}

interface MeasuredWorkflowStats {
  calls: number
  requestBytes: number
  responseTextBytes: number
  inlineImageCount: number
}

async function runTimedCall(client: Client, name: string, args: Record<string, unknown>, stats: MeasuredWorkflowStats) {
  stats.calls += 1
  stats.requestBytes += Buffer.byteLength(JSON.stringify({ name, arguments: args }), 'utf8')
  const res = await client.callTool({ name, arguments: args })
  expect(res.isError, `Benchmark tool call "${name}" failed: ${JSON.stringify(res.content)}`).not.toBe(true)
  const items = (res.content ?? []) as Array<{ type: string; text?: string; data?: string }>
  for (const item of items) {
    if (item.type === 'text' && item.text) {
      stats.responseTextBytes += Buffer.byteLength(item.text, 'utf8')
    } else if (item.type === 'image') {
      stats.inlineImageCount += 1
    }
  }
  return res
}

describe('v2 measured token benchmark (executed v0.6 27-tool vs executed v2 7-tool)', () => {
  it('measures real tools/list schemas AND real executed 10-slide build + 3-slide revision tool I/O', async () => {
    const tmpDir = mkdtempSync(join(tmpdir(), 'ppt-bench-'))
    const cacheDir = join(tmpDir, 'cache')
    try {
      const dummyPptx = join(tmpDir, 'bench.pptx')
      const pptxBuf = await buildSyntheticPptx({
        slides: [
          {
            backgroundHex: '#FFFFFF',
            shapes: [{ id: '2', name: 'Title', left: 48, top: 48, width: 864, height: 50, text: 'Bench' }],
          },
        ],
      })
      writeFileSync(dummyPptx, pptxBuf)

      // ---------------------------------------------------------------------
      // 1. Executed v0.6 Legacy 27-tool workflow
      // ---------------------------------------------------------------------
      const legacyPool = new ConnectionPool()
      const legacyState = attachMockLivePool(legacyPool, dummyPptx)
      const legacyServer = new McpServer({ name: 'powerpoint-mcp-v06', version: '0.6.0' })
      registerTools(
        legacyServer,
        legacyPool,
        () => 'bench-legacy',
        () => 1,
      )
      const [lcTransport, lsTransport] = InMemoryTransport.createLinkedPair()
      const legacyClient = new Client({ name: 'bench-client', version: '1.0.0' })
      await Promise.all([legacyServer.connect(lsTransport), legacyClient.connect(lcTransport)])

      const legacyList = await legacyClient.listTools()
      const legacyStats: MeasuredWorkflowStats = {
        calls: 0,
        requestBytes: 0,
        responseTextBytes: 0,
        inlineImageCount: 0,
      }

      // Shared canonical 10-slide outline + 3-slide revision executed by BOTH v0.6 and v2 (P2-D)
      const sharedOutline = Array.from({ length: 10 }, (_, idx) => {
        const n = idx + 1
        if (n === 1) {
          return {
            kind: 'title' as const,
            title: 'Benchmark Deck',
            subtitle: 'Measured end-to-end execution',
          }
        }
        if (n % 2 === 0) {
          return {
            kind: 'card-grid' as const,
            title: `Slide ${n}: Architecture Pillar`,
            cards: [
              { title: 'Column A', body: `Concise detail for slide ${n} left card.` },
              { title: 'Column B', body: `Concise detail for slide ${n} right card.` },
            ],
          }
        }
        return {
          kind: 'bullets' as const,
          title: `Slide ${n}: Key Outcomes`,
          bullets: [`First concise outcome on slide ${n}`, `Second concise outcome on slide ${n}`],
        }
      })
      const sharedRevisionTargets = [2, 3, 4] as const // 1-based slides 2, 3, 4 (0-based indices 1, 2, 3)

      await runTimedCall(legacyClient, 'list_presentations', {}, legacyStats)
      await runTimedCall(legacyClient, 'inspect_deck', { presentationId: 'bench-deck' }, legacyStats)

      // Build the EXACT same 10-slide outline in legacy v0.6 style (manual shapes + inspect + screenshot per slide)
      for (let i = 0; i < sharedOutline.length; i++) {
        const spec = sharedOutline[i]!
        const slideIdx0 = i + 1 // slide 0 is initial slide; new slides occupy indices 1..10
        let code: string
        if (spec.kind === 'title') {
          code = `const s = context.presentation.slides.add(); await context.sync(); s.shapes.addTextBox(${JSON.stringify(spec.title)}, { left: 48, top: 180, width: 864, height: 64 }); s.shapes.addTextBox(${JSON.stringify(spec.subtitle)}, { left: 48, top: 260, width: 734, height: 48 }); await context.sync();`
        } else if (spec.kind === 'card-grid') {
          code = `const s = context.presentation.slides.add(); await context.sync(); s.shapes.addTextBox(${JSON.stringify(spec.title)}, { left: 48, top: 48, width: 864, height: 44 }); s.shapes.addGeometricShape("Rectangle", { left: 48, top: 120, width: 422, height: 220 }); s.shapes.addTextBox(${JSON.stringify(spec.cards[0]!.title)}, { left: 68, top: 140, width: 382, height: 28 }); s.shapes.addTextBox(${JSON.stringify(spec.cards[0]!.body)}, { left: 68, top: 176, width: 382, height: 120 }); s.shapes.addGeometricShape("Rectangle", { left: 490, top: 120, width: 422, height: 220 }); s.shapes.addTextBox(${JSON.stringify(spec.cards[1]!.title)}, { left: 510, top: 140, width: 382, height: 28 }); s.shapes.addTextBox(${JSON.stringify(spec.cards[1]!.body)}, { left: 510, top: 176, width: 382, height: 120 }); await context.sync();`
        } else {
          code = `const s = context.presentation.slides.add(); await context.sync(); s.shapes.addTextBox(${JSON.stringify(spec.title)}, { left: 48, top: 48, width: 864, height: 44 }); s.shapes.addTextBox(${JSON.stringify(spec.bullets.map((b) => `• ${b}`).join('\n'))}, { left: 48, top: 120, width: 864, height: 300 }); await context.sync();`
        }
        await runTimedCall(legacyClient, 'execute_officejs', { presentationId: 'bench-deck', code }, legacyStats)
        await runTimedCall(
          legacyClient,
          'inspect_slide',
          { presentationId: 'bench-deck', slideRange: String(slideIdx0) },
          legacyStats,
        )
        await runTimedCall(
          legacyClient,
          'screenshot_slide',
          { presentationId: 'bench-deck', slideIndex: slideIdx0, width: 1280 },
          legacyStats,
        )
      }
      // Same 3-slide revision targeting 1-based slides 2, 3, 4 (0-based indices 1, 2, 3)
      for (const slideNum1 of sharedRevisionTargets) {
        const sIdx0 = slideNum1 - 1
        await runTimedCall(
          legacyClient,
          'inspect_slide',
          { presentationId: 'bench-deck', slideRange: String(sIdx0) },
          legacyStats,
        )
        await runTimedCall(
          legacyClient,
          'execute_officejs',
          {
            presentationId: 'bench-deck',
            code: `const s = context.presentation.slides.items[${sIdx0}]; s.shapes.items[0].textFrame.textRange.text = ${JSON.stringify(`Revised Slide ${slideNum1}`)}; await context.sync();`,
          },
          legacyStats,
        )
        await runTimedCall(
          legacyClient,
          'screenshot_slide',
          { presentationId: 'bench-deck', slideIndex: sIdx0, width: 1280 },
          legacyStats,
        )
      }
      await legacyClient.close()

      // ---------------------------------------------------------------------
      // 2. Executed v2 7-tool workflow (EXACT same outline & revision targets)
      // ---------------------------------------------------------------------
      const v2Pool = new ConnectionPool()
      const v2State = attachMockLivePool(v2Pool, dummyPptx)
      const v2Server = new McpServer({ name: 'powerpoint-mcp-v2', version: '2.0.0' })
      registerV2Tools(v2Server, {
        bridge: new InProcessBridgeClient(v2Pool),
        serverVersion: '2.0.0',
        transportMode: 'in-memory',
        renderCacheDir: cacheDir,
      })
      const [vcTransport, vsTransport] = InMemoryTransport.createLinkedPair()
      const v2Client = new Client({ name: 'bench-client', version: '1.0.0' })
      await Promise.all([v2Server.connect(vsTransport), v2Client.connect(vcTransport)])

      const v2List = await v2Client.listTools()
      const v2Stats: MeasuredWorkflowStats = { calls: 0, requestBytes: 0, responseTextBytes: 0, inlineImageCount: 0 }

      await runTimedCall(v2Client, 'deck_status', { probeCapabilities: false }, v2Stats)
      await runTimedCall(v2Client, 'deck_read', { view: 'summary', target: { presentationId: 'bench-deck' } }, v2Stats)
      await runTimedCall(v2Client, 'deck_read', { view: 'sdk', query: 'layout' }, v2Stats)

      // Build the EXACT same 10-slide outline in 2 batched deck_edit compose calls (5 slides each)
      const composeOps = sharedOutline.map((spec) =>
        spec.kind === 'title'
          ? { op: 'compose', template: 'title', content: { title: spec.title, subtitle: spec.subtitle } }
          : spec.kind === 'card-grid'
            ? { op: 'compose', template: 'card-grid', content: { title: spec.title, cards: spec.cards } }
            : { op: 'compose', template: 'bullets', content: { title: spec.title, bullets: spec.bullets } },
      )
      await runTimedCall(
        v2Client,
        'deck_edit',
        { target: { presentationId: 'bench-deck' }, skipLint: true, ops: composeOps.slice(0, 5) },
        v2Stats,
      )
      await runTimedCall(
        v2Client,
        'deck_edit',
        { target: { presentationId: 'bench-deck' }, skipLint: true, ops: composeOps.slice(5, 10) },
        v2Stats,
      )

      // Same 3-slide surgical revision targeting the title text shape on 1-based slides 2, 3, 4 in ONE batched deck_edit call
      const revisionOps = sharedRevisionTargets.map((slideNum) => ({
        op: 'setText',
        slide: slideNum,
        shapeId: v2State.slides[slideNum - 1]!.shapes.find((s) => s.text !== null)!.id,
        text: `Revised Slide ${slideNum}`,
      }))
      await runTimedCall(
        v2Client,
        'deck_edit',
        { target: { presentationId: 'bench-deck' }, skipLint: true, ops: revisionOps },
        v2Stats,
      )

      // Quality gate: Tier-1 + file-first visual bundle (0 inline PNGs in authoring context) + submitVerdict
      const checkRes = await runTimedCall(
        v2Client,
        'deck_check',
        {
          mode: 'check',
          target: { presentationId: 'bench-deck' },
          includeVisualBundle: true,
          authorModelFamily: 'gemini',
        },
        v2Stats,
      )
      const checkJson = JSON.parse(
        (checkRes.content as Array<{ type: string; text?: string }>).find((c) => c.type === 'text')?.text ?? '{}',
      ) as { visualReviewBundle?: { bundleId: string; deckRevision: string; images: unknown[] } }
      expect(checkJson.visualReviewBundle?.bundleId).toBeTruthy()
      const externalReviewerImages = checkJson.visualReviewBundle?.images.length ?? 0

      await runTimedCall(
        v2Client,
        'deck_check',
        {
          mode: 'submitVerdict',
          target: { presentationId: 'bench-deck' },
          verdict: {
            bundleId: checkJson.visualReviewBundle!.bundleId,
            deckRevision: checkJson.visualReviewBundle!.deckRevision,
            authorModelFamily: 'gemini',
            reviewerModelFamily: 'openai',
            criteria: DEFAULT_VISUAL_RUBRIC.map((r) => ({
              id: r.id,
              passed: true,
              evidence: 'Measured benchmark check',
            })),
          },
        },
        v2Stats,
      )
      await v2Client.close()

      // ---------------------------------------------------------------------
      // 2.5 P2-D: Assert IDENTICAL final presentation state & revisions between v0.6 and v2!
      // ---------------------------------------------------------------------
      expect(legacyState.slides.length).toBe(11)
      expect(v2State.slides.length).toBe(legacyState.slides.length)
      for (let idx = 0; idx < legacyState.slides.length; idx++) {
        const legacyTexts = legacyState.slides[idx]!.shapes.map((s) => s.text).filter((t): t is string => Boolean(t))
        const v2Texts = v2State.slides[idx]!.shapes.map((s) => s.text).filter((t): t is string => Boolean(t))
        expect(legacyTexts).toEqual(v2Texts)
      }
      for (const slideNum1 of sharedRevisionTargets) {
        expect(legacyState.slides[slideNum1 - 1]!.shapes.find((s) => s.text !== null)!.text).toBe(
          `Revised Slide ${slideNum1}`,
        )
        expect(v2State.slides[slideNum1 - 1]!.shapes.find((s) => s.text !== null)!.text).toBe(
          `Revised Slide ${slideNum1}`,
        )
      }

      // ---------------------------------------------------------------------
      // 3. Honest measured accounting (separating measured bytes, author est., reviewer cost)
      // ---------------------------------------------------------------------
      const legacySchemaBytes = Buffer.byteLength(JSON.stringify(legacyList.tools), 'utf8')
      const v2SchemaBytes = Buffer.byteLength(JSON.stringify(v2List.tools), 'utf8')
      const schemaReductionPct = Math.round(((legacySchemaBytes - v2SchemaBytes) / legacySchemaBytes) * 1000) / 10

      const legacyIoBytes = legacyStats.requestBytes + legacyStats.responseTextBytes
      const v2IoBytes = v2Stats.requestBytes + v2Stats.responseTextBytes

      // Conservative 1,500 vision tokens per inline image returned into the authoring session context
      const legacyAuthorTokens =
        estTokens(legacySchemaBytes) + estTokens(legacyIoBytes) + legacyStats.inlineImageCount * 1_500
      const v2AuthorTokens = estTokens(v2SchemaBytes) + estTokens(v2IoBytes) + v2Stats.inlineImageCount * 1_500
      const authorContextReductionPct =
        Math.round(((legacyAuthorTokens - v2AuthorTokens) / legacyAuthorTokens) * 1000) / 10
      const textPlusSchemaReductionPct =
        Math.round(
          ((legacySchemaBytes + legacyIoBytes - (v2SchemaBytes + v2IoBytes)) / (legacySchemaBytes + legacyIoBytes)) *
            1000,
        ) / 10
      const externalReviewerEstImageTokens = externalReviewerImages * 1_500

      console.log(
        JSON.stringify({
          benchmark: 'executed-equivalent-workload-v0.6-vs-v2',
          toolCount: { v06: legacyList.tools.length, v2: v2List.tools.length },
          measuredSchemaBytes: { v06: legacySchemaBytes, v2: v2SchemaBytes, reductionPct: schemaReductionPct },
          measuredExecutedCalls: { v06: legacyStats.calls, v2: v2Stats.calls },
          measuredExecutedTextIoBytes: { v06: legacyIoBytes, v2: v2IoBytes },
          measuredTextPlusSchemaReductionPct: textPlusSchemaReductionPct,
          inlineImagesInAuthorContext: { v06: legacyStats.inlineImageCount, v2: v2Stats.inlineImageCount },
          estimatedAuthorContextTokens: {
            v06: legacyAuthorTokens,
            v2: v2AuthorTokens,
            reductionPct: authorContextReductionPct,
          },
          externalReviewerOutOfBandCost: {
            renderedSlidePngs: externalReviewerImages,
            estimatedImageTokens: externalReviewerEstImageTokens,
          },
        }),
      )

      expect(legacyList.tools.length).toBeGreaterThanOrEqual(20)
      expect(v2List.tools.length).toBe(7)
      expect(legacyStats.calls).toBe(41)
      expect(v2Stats.calls).toBe(8)
      expect(legacyStats.inlineImageCount).toBe(13)
      expect(v2Stats.inlineImageCount).toBe(0)
      expect(schemaReductionPct).toBeGreaterThanOrEqual(70)
      expect(authorContextReductionPct).toBeGreaterThanOrEqual(60)
    } finally {
      rmSync(tmpDir, { recursive: true, force: true })
    }
  }, 30_000)
})
