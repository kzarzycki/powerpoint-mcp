import { execFileSync, spawnSync } from 'node:child_process'
import { cpSync, existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { createServer } from 'node:net'
import { tmpdir } from 'node:os'
import { join, resolve } from 'node:path'
import { deflateSync } from 'node:zlib'
import { Client } from '@modelcontextprotocol/sdk/client/index.js'
import { StdioClientTransport } from '@modelcontextprotocol/sdk/client/stdio.js'
import { InMemoryTransport } from '@modelcontextprotocol/sdk/inMemory.js'
import { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js'
import JSZip from 'jszip'
import { afterEach, describe, expect, it } from 'vitest'
import { WebSocket } from 'ws'
import { CommandOutcomeError, ConnectionPool } from '../bridge.ts'
import { composeSlide } from './compose.ts'
import { type BridgeClient, InProcessBridgeClient } from './daemon.ts'
import { readLiveDeckModel } from './live-extractor.ts'
import { buildSyntheticPptx } from './offline-extractor.ts'
import { DEFAULT_VISUAL_RUBRIC, lintDeckModel } from './quality-engine.ts'
import { detectLibreOfficeVersion, isValidPngBuffer } from './renderer.ts'
import { compileDeckSdkScript, getSdkReference } from './sdk.ts'
import { registerV2Tools, V2_TOOL_NAMES } from './tools.ts'

const REPO_ROOT = resolve(import.meta.dirname, '..', '..')
const DIST_CJS = resolve(REPO_ROOT, 'dist', 'index.cjs')
const ADDIN_DIR = resolve(REPO_ROOT, 'addin')
const PKG_JSON = resolve(REPO_ROOT, 'package.json')
const AsyncFunction = Object.getPrototypeOf(async () => {}).constructor as new (
  ...args: string[]
) => (...fnArgs: unknown[]) => Promise<unknown>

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

// Minimal valid CRC-32 + zlib PNG for simulated live PowerPoint getImageAsBase64 & local image tests
function makeValidPngBuffer(width = 32, height = 18): Buffer {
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
  return Buffer.concat([sig, chunk('IHDR', ihdr), chunk('IDAT', deflateSync(raw)), chunk('IEND', Buffer.alloc(0))])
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

async function waitForPortBindable(port: number, timeoutMs = 4_000): Promise<boolean> {
  const deadline = Date.now() + timeoutMs
  while (Date.now() < deadline) {
    const ok = await new Promise<boolean>((resolveCheck) => {
      const srv = createServer()
      srv.once('error', () => resolveCheck(false))
      srv.listen(port, '127.0.0.1', () => {
        srv.close(() => resolveCheck(true))
      })
    })
    if (ok) return true
    await new Promise((r) => setTimeout(r, 80))
  }
  return false
}

function parseToolJson(result: unknown): Record<string, unknown> {
  const items = (result as { content?: Array<{ type: string; text?: string }> }).content ?? []
  const textItem = items.find((c) => c.type === 'text')
  if (!textItem?.text) throw new Error('Expected JSON text tool response')
  return JSON.parse(textItem.text) as Record<string, unknown>
}

// ---------------------------------------------------------------------------
// Faithful Simulated PowerPoint Host (executes REAL LIVE_READ_DECK_CODE &
// REAL OOXML export/reimport; fails explicitly on unsupported ops/capabilities!)
// ---------------------------------------------------------------------------

interface SimShape {
  id: string
  name: string
  type: string
  left: number
  top: number
  width: number
  height: number
  rotation?: number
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
  /** Optional raw single-slide OOXML base64 zip (populated on reimport of notes/charts) */
  exportedZipBase64?: string
  imagesInserted: Array<{ base64Length: number; left?: number; top?: number; width?: number; height?: number }>
}

interface SimHostOptions {
  slideWidth?: number
  slideHeight?: number
  initialBgColor?: string | null
  supportsExportAsBase64?: boolean
  supportsGetFileAsync?: boolean
  supportsSetSelectedDataAsync?: boolean
  fullDeckOoxmlBuffer?: Buffer
}

function createFakeOfficeContext(slides: SimSlide[], opts: SimHostOptions, singleSlideZipBase64: string) {
  let nextSlideSeq = 200
  const pngBase64 = makeValidPngBuffer(32, 18).toString('base64')
  const slideWidth = opts.slideWidth ?? 960
  const slideHeight = opts.slideHeight ?? 540

  const makeSlideProxy = (s: SimSlide) => ({
    get id() {
      return s.id
    },
    load() {},
    layout: {
      get name() {
        return s.layoutName
      },
      load() {},
    },
    background:
      s.bgColor !== null
        ? {
            fill: {
              foregroundColor: s.bgColor,
              type: 'Solid',
              load() {},
              setSolidColor(c: string) {
                s.bgColor = c
              },
            },
          }
        : undefined,
    shapes: {
      get items() {
        return s.shapes.map((sh) => ({
          ...sh,
          fill: {
            foregroundColor: sh.fillColor,
            type: sh.fillType === 'solid' ? 'Solid' : 'NoFill',
            load() {},
          },
          getTextFrameOrNullObject() {
            if (sh.text === null) return { isNullObject: true, load() {} }
            return {
              isNullObject: false,
              load() {},
              textRange: {
                get text() {
                  return sh.text ?? ''
                },
                set text(v: string) {
                  sh.text = v
                },
                load() {},
                font: {
                  ...(sh.font ?? {}),
                  load() {},
                },
              },
            }
          },
        }))
      },
      load() {},
    },
    delete() {
      const idx = slides.findIndex((x) => x.id === s.id)
      if (idx !== -1) slides.splice(idx, 1)
    },
    getImageAsBase64() {
      return { value: pngBase64 }
    },
    ...(opts.supportsExportAsBase64 !== false
      ? {
          exportAsBase64() {
            return { value: s.exportedZipBase64 ?? singleSlideZipBase64 }
          },
        }
      : {}),
  })

  const context = {
    async sync() {},
    presentation: {
      pageSetup: {
        slideWidth,
        slideHeight,
        load() {},
      },
      slideMasters: {
        items: [
          {
            id: 'master-1',
            name: 'Default Master',
            layouts: {
              items: [{ id: 'layout-1', name: 'Title Slide' }],
            },
          },
        ],
        load() {},
      },
      slides: {
        get items() {
          return slides.map(makeSlideProxy)
        },
        load() {},
      },
      ...(opts.supportsExportAsBase64 !== false
        ? {
            insertSlidesFromBase64(base64: string, insertOpts?: { targetSlideId?: string }) {
              const newId = `slide-reimp-${nextSlideSeq++}`
              const newSlide: SimSlide = {
                id: newId,
                layoutName: 'Blank',
                bgColor: '#FFFFFF',
                shapes: [],
                exportedZipBase64: base64,
                imagesInserted: [],
              }
              if (insertOpts?.targetSlideId) {
                const idx = slides.findIndex((x) => x.id === insertOpts.targetSlideId)
                if (idx !== -1) {
                  slides.splice(idx + 1, 0, newSlide)
                  return
                }
              }
              slides.push(newSlide)
            },
          }
        : {}),
    },
  }

  const Office = {
    FileType: { Compressed: 'compressed' },
    CoercionType: { Image: 'image' },
    GoToType: { Index: 'index' },
    AsyncResultStatus: { Succeeded: 'succeeded', Failed: 'failed' },
    context: {
      document: {
        ...(opts.supportsGetFileAsync && opts.fullDeckOoxmlBuffer
          ? {
              getFileAsync(_fileType: string, _opts: unknown, cb: (r: unknown) => void) {
                const bytes = [...opts.fullDeckOoxmlBuffer!]
                cb({
                  status: 'succeeded',
                  value: {
                    sliceCount: 1,
                    getSliceAsync(_idx: number, scb: (sr: unknown) => void) {
                      scb({ status: 'succeeded', value: { data: bytes } })
                    },
                    closeAsync() {},
                  },
                })
              },
            }
          : {}),
        ...(opts.supportsSetSelectedDataAsync !== false
          ? {
              goToByIdAsync(_id: number, _type: string, cb: (r: unknown) => void) {
                cb({ status: 'succeeded' })
              },
              setSelectedDataAsync(data: string, imgOpts: Record<string, unknown>, cb: (r: unknown) => void) {
                const target = slides[slides.length - 1]
                target?.imagesInserted.push({
                  base64Length: data.length,
                  left: imgOpts.imageLeft as number | undefined,
                  top: imgOpts.imageTop as number | undefined,
                  width: imgOpts.imageWidth as number | undefined,
                  height: imgOpts.imageHeight as number | undefined,
                })
                cb({ status: 'succeeded' })
              },
            }
          : {}),
      },
    },
  }

  return { context, Office }
}

async function connectSimulatedAddin(
  bridgePort: number,
  documentUrl: string,
  hostOpts: SimHostOptions = {},
): Promise<{ ws: WebSocket; slides: SimSlide[] }> {
  const singleSlideZipBase64 = (
    await buildSyntheticPptx({
      slideWidthPt: hostOpts.slideWidth ?? 960,
      slideHeightPt: hostOpts.slideHeight ?? 540,
      slides: [
        {
          backgroundHex: '#FFFFFF',
          shapes: [{ id: '2', name: 'Title', left: 48, top: 48, width: 600, height: 50, text: 'Slide 1' }],
        },
      ],
    })
  ).toString('base64')

  return new Promise((resolveConn, reject) => {
    let nextSlideNum = 2
    let nextShapeNum = 10

    const slides: SimSlide[] = [
      {
        id: 'slide-1',
        layoutName: 'Title Slide',
        bgColor: hostOpts.initialBgColor !== undefined ? hostOpts.initialBgColor : '#FFFFFF',
        shapes: [
          {
            id: 'shape-1',
            name: 'Title 1',
            type: 'TextBox',
            left: 60,
            top: 80,
            width: 600,
            height: 60,
            rotation: 0,
            fillColor: null,
            fillType: 'none',
            text: 'Initial Live Deck',
            font: { size: 32, bold: true, color: '#000000', name: 'Calibri' },
          },
        ],
        imagesInserted: [],
      },
    ]

    const { context, Office } = createFakeOfficeContext(slides, hostOpts, singleSlideZipBase64)

    const ws = new WebSocket(`ws://127.0.0.1:${bridgePort}`, {
      headers: { Origin: `http://localhost:${bridgePort}` },
    })

    ws.on('open', () => {
      ws.send(JSON.stringify({ type: 'ready', documentUrl }))
      setTimeout(() => resolveConn({ ws, slides }), 100)
    })

    ws.on('error', reject)

    ws.on('message', async (raw) => {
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
              PowerPointApi_1_8: hostOpts.supportsExportAsBase64 !== false,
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
        const createdIds = new Map<string, string>()
        let lastCreatedId: string | null = null
        const completed: Array<Record<string, unknown>> = []
        let failed: Record<string, unknown> | null = null
        const unattempted: number[] = []

        const findSlide = (slideNum?: unknown, slideId?: unknown): SimSlide => {
          let tid = typeof slideId === 'string' ? slideId : undefined
          if (tid === '$lastCreated') tid = lastCreatedId ?? undefined
          else if (tid?.startsWith('$created:')) tid = createdIds.get(tid)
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
              slides.push({ id, layoutName: 'Blank', bgColor: '#FFFFFF', shapes: [], imagesInserted: [] })
              lastCreatedId = id
              if (typeof op.refId === 'string') createdIds.set(op.refId, id)
              completed.push({ index: i, op: op.op, slideId: id, slideCount: slides.length })
            } else if (op.op === 'duplicateSlide') {
              if (hostOpts.supportsExportAsBase64 === false) {
                throw new Error(
                  'PowerPointApi 1.8 slide.exportAsBase64 / insertSlidesFromBase64 is not supported on this host',
                )
              }
              const src = findSlide(op.slide, op.slideId)
              const id = `slide-${nextSlideNum++}`
              const copy: SimSlide = {
                id,
                layoutName: src.layoutName,
                bgColor: src.bgColor,
                shapes: src.shapes.map((sh) => ({ ...sh })),
                imagesInserted: [],
              }
              const afterSlide =
                op.insertAfter !== undefined || op.insertAfterSlideId
                  ? findSlide(op.insertAfter, op.insertAfterSlideId)
                  : src
              const afterIdx = slides.findIndex((x) => x.id === afterSlide.id)
              slides.splice(afterIdx + 1, 0, copy)
              lastCreatedId = id
              if (typeof op.refId === 'string') createdIds.set(op.refId, id)
              completed.push({
                index: i,
                op: op.op,
                slideId: id,
                duplicatedFromSlideId: src.id,
                slideCount: slides.length,
              })
            } else if (op.op === 'insertImage') {
              if (hostOpts.supportsSetSelectedDataAsync === false) {
                throw new Error(
                  'Office Common API setSelectedDataAsync(CoercionType.Image) is not supported on this host',
                )
              }
              const s = findSlide(op.slide, op.slideId)
              const imgShapeId = `shape-${nextShapeNum++}`
              s.shapes.push({
                id: imgShapeId,
                name: 'Picture',
                type: 'Picture',
                left: typeof op.left === 'number' ? op.left : 48,
                top: typeof op.top === 'number' ? op.top : 48,
                width: typeof op.width === 'number' ? op.width : 120,
                height: typeof op.height === 'number' ? op.height : 80,
                rotation: 0,
                fillColor: null,
                fillType: 'none',
                text: null,
                font: null,
              })
              s.imagesInserted.push({
                base64Length: String(op.base64Data ?? '').length,
                left: typeof op.left === 'number' ? op.left : undefined,
                top: typeof op.top === 'number' ? op.top : undefined,
                width: typeof op.width === 'number' ? op.width : undefined,
                height: typeof op.height === 'number' ? op.height : undefined,
              })
              completed.push({
                index: i,
                op: op.op,
                slideId: s.id,
                shapeId: imgShapeId,
                inserted: true,
                verifiedOnTargetSlide: true,
              })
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
                rotation: 0,
                fillColor: typeof op.fill === 'string' ? op.fill : null,
                fillType: typeof op.fill === 'string' ? 'solid' : 'none',
                text: typeof op.text === 'string' ? op.text : null,
                font: (op.font as SimShape['font']) ?? null,
              })
              completed.push({ index: i, op: op.op, shapeId: id })
            } else if (op.op === 'addTable') {
              const s = findSlide(op.slide, op.slideId)
              const id = `shape-${nextShapeNum++}`
              s.shapes.push({
                id,
                name: 'Table',
                type: 'Table',
                left: Number(op.left),
                top: Number(op.top),
                width: Number(op.width),
                height: Number(op.height),
                rotation: 0,
                fillColor: null,
                fillType: 'none',
                text: null,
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
            } else if (op.op === 'deleteSlide') {
              const delTarget = findSlide(op.slide, op.slideId)
              const delIdx = slides.findIndex((x) => x.id === delTarget.id)
              if (delIdx >= 0) slides.splice(delIdx, 1)
              completed.push({ index: i, op: op.op, deletedSlideId: delTarget.id })
            } else if (op.op === 'reorderSlide') {
              const moveTarget = findSlide(op.slide, op.slideId)
              const fromIdx = slides.findIndex((x) => x.id === moveTarget.id)
              const toIdx = Math.max(0, Math.min(slides.length - 1, Number(op.toPosition ?? 1) - 1))
              if (fromIdx >= 0) {
                const [moved] = slides.splice(fromIdx, 1)
                slides.splice(toIdx, 0, moved!)
              }
              completed.push({ index: i, op: op.op, slideId: moveTarget.id })
            } else if (op.op === 'deleteShapes') {
              const s = findSlide(op.slide, op.slideId)
              const ids = (op.shapeIds ?? []) as string[]
              const missing = ids.filter((id) => !s.shapes.some((x) => x.id === id))
              if (missing.length > 0) throw new Error(`Shape(s) not found before delete: ${missing.join(', ')}`)
              s.shapes = s.shapes.filter((x) => !ids.includes(x.id))
              completed.push({ index: i, op: op.op, deletedShapeIds: ids })
            } else {
              // P2-18: NEVER silently succeed on unsupported batch ops!
              throw new Error(`Unsupported simulated batch operation: ${String(op.op)}`)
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
        try {
          // P2-18: Execute the ACTUAL JS code (LIVE_READ_DECK_CODE, LIVE_CANVAS_DIMENSIONS_CODE,
          // atomic reimport code, getImageAsBase64, etc.) against the mock Office context!
          const fn = new AsyncFunction('context', 'PowerPoint', 'Office', code)
          const result = await fn(context, {}, Office)
          ws.send(JSON.stringify({ type: 'response', id: msg.id, data: result === undefined ? null : result }))
        } catch (err) {
          ws.send(
            JSON.stringify({
              type: 'error',
              id: msg.id,
              error: { message: err instanceof Error ? err.message : String(err) },
            }),
          )
        }
        return
      }

      ws.send(JSON.stringify({ type: 'error', id: msg.id, error: { message: `Unknown action ${msg.action}` } }))
    })
  })
}

// ---------------------------------------------------------------------------
// Suite 1: Compose Constraint Kernel + Worker SDK + Offline Golden Deck +
//          LibreOffice + Synthetic Verdict Protocol + Fail-Closed Patching
// ---------------------------------------------------------------------------

describe('v2 E2E Suite 1: compose layout kernel, worker SDK, offline golden deck, LibreOffice & fail-closed checks', () => {
  it('enforces full non-overlap/reflow constraints in composeSlide and rejects impossible layouts (P1-01)', () => {
    // 12-card grid on 960x540 cannot fit without child/card overflow -> MUST throw COMPOSE_LAYOUT_OVERFLOW
    expect(() =>
      composeSlide({
        template: 'card-grid',
        content: {
          title: 'Overcrowded Grid',
          cards: Array.from({ length: 12 }, (_, i) => ({
            title: `Card ${i + 1}`,
            body: 'Substantial card body content that requires readable height.',
          })),
        },
      }),
    ).toThrow(/COMPOSE_LAYOUT_OVERFLOW/)

    // Undersized canvas -> MUST throw COMPOSE_LAYOUT_OVERFLOW
    expect(() =>
      composeSlide({
        template: 'title',
        slideWidth: 260,
        slideHeight: 200,
        content: { title: 'Too Small Canvas' },
      }),
    ).toThrow(/COMPOSE_LAYOUT_OVERFLOW/)

    // Extremely long unbreakable wall of bullets -> MUST throw COMPOSE_LAYOUT_OVERFLOW
    expect(() =>
      composeSlide({
        template: 'bullets',
        content: {
          title: 'Wall of Text',
          bullets: Array.from({ length: 24 }, (_, i) => `Bullet line ${i + 1} with extended prose details.`),
        },
      }),
    ).toThrow(/COMPOSE_LAYOUT_OVERFLOW/)

    // Chart template emits native `insertChart` op (NOT a fake RoundRectangle text summary) (P1-03)
    const chartComposed = composeSlide({
      template: 'chart',
      content: {
        title: 'Quarterly Revenue',
        chart: {
          type: 'column',
          categories: ['Q1', 'Q2', 'Q3'],
          series: [{ name: 'ARR ($M)', values: [1.2, 2.1, 3.4] }],
        },
        notes: 'Revenue accelerated in Q3.',
      },
    })
    expect(chartComposed.ops.some((o) => o.op === 'insertChart')).toBe(true)
    expect(chartComposed.ops.some((o) => o.op === 'setNotes')).toBe(true)
    expect(chartComposed.ops.some((o) => o.op === 'addShape')).toBe(false)
    expect(chartComposed.syntheticSlide.chart?.chartXml).toContain('<c:barChart>')

    // P1-E: Table cell overflow -> MUST throw COMPOSE_LAYOUT_OVERFLOW
    expect(() =>
      composeSlide({
        template: 'table',
        content: {
          title: 'Overflowing Table',
          headers: ['Col 1', 'Col 2', 'Col 3', 'Col 4'],
          rows: Array.from({ length: 8 }, (_, r) => [
            `Row ${r + 1}`,
            'Extremely verbose multi-sentence paragraph jammed into a narrow table cell that cannot possibly fit vertically.',
            'More text',
            'Even more text',
          ]),
        },
      }),
    ).toThrow(/COMPOSE_LAYOUT_OVERFLOW/)

    // P1-E2: Valid table compose carries the validated font specification onto the live `addTable` op
    const validTable = composeSlide({
      template: 'table',
      content: {
        title: 'Quarterly Metrics',
        headers: ['Metric', 'Q1', 'Q2'],
        rows: [
          ['ARR', '$4.2M', '$5.1M'],
          ['Retention', '118%', '121%'],
        ],
      },
    })
    const tableOp = validTable.ops.find((o) => o.op === 'addTable')
    expect(tableOp).toBeDefined()
    expect(tableOp && tableOp.op === 'addTable' ? tableOp.font?.size : undefined).toBe(
      validTable.syntheticSlide.shapes.find((s) => s.name === 'Data Table')?.fontSizePt,
    )
    expect(tableOp && tableOp.op === 'addTable' ? tableOp.font?.color : undefined).toMatch(/^#[0-9A-F]{6}$/)

    // P1-E: Composing onto an existing slide with an overlapping shape -> MUST throw COMPOSE_LAYOUT_OVERFLOW
    expect(() =>
      composeSlide({
        template: 'title',
        slide: 1,
        existingShapes: [{ name: 'Existing Banner', left: 48, top: 150, width: 800, height: 180 }],
        content: { title: 'Colliding Title', subtitle: 'Would overlap existing banner' },
      }),
    ).toThrow(/COMPOSE_LAYOUT_OVERFLOW/)
  })

  it('compiles SDK scripts inside a terminable worker, preserves distinct per-slide refs, and traps getter loops (P1-05, P1-06)', async () => {
    // P1-05: Two interleaved addSlide() builders retain distinct $created:0 / $created:1 refs!
    const multiSlidePlan = await compileDeckSdkScript(
      `
      const first = deck.addSlide();
      const second = deck.addSlide();
      first.setBackground('#FFFFFF').setNotes('Notes for slide 1');
      second.setBackground('#000000').addChart({
        chartType: 'column',
        title: 'Growth',
        categories: ['A', 'B'],
        series: [{ name: 'S1', values: [10, 20] }],
      });
      return { slideWidth: deck.slideWidth, slideHeight: deck.slideHeight };
    `,
      { slideWidth: 720, slideHeight: 540 },
    )

    expect(multiSlidePlan.result).toEqual({ slideWidth: 720, slideHeight: 540 })
    const addOps = multiSlidePlan.ops.filter((o) => o.op === 'addSlide')
    expect(addOps).toHaveLength(2)
    expect(addOps[0]?.refId).toBe('$created:0')
    expect(addOps[1]?.refId).toBe('$created:1')
    const bgOps = multiSlidePlan.ops.filter((o) => o.op === 'setBackground')
    expect(bgOps[0]?.slideId).toBe('$created:0')
    expect(bgOps[0]?.color).toBe('#FFFFFF')
    expect(bgOps[1]?.slideId).toBe('$created:1')
    expect(bgOps[1]?.color).toBe('#000000')
    expect(multiSlidePlan.ops.some((o) => o.op === 'setNotes' && o.slideId === '$created:0')).toBe(true)
    expect(multiSlidePlan.ops.some((o) => o.op === 'insertChart' && o.slideId === '$created:1')).toBe(true)

    // P1-06: Pathological getter evaluated during JSON.stringify is trapped inside the worker and terminated!
    await expect(
      compileDeckSdkScript(`return { get hang() { while (true) {} } };`, { timeoutMs: 250 }),
    ).rejects.toThrow(/SCRIPT_TIMEOUT|timed out/i)

    // P1-06 / P2-15: maxResultBytes enforced
    await expect(compileDeckSdkScript(`return 'x'.repeat(4096);`, { maxResultBytes: 1024 })).rejects.toThrow(
      /RESULT_TOO_LARGE/,
    )

    // Enforces maxCommands cap
    await expect(
      compileDeckSdkScript(
        `const s = deck.slide(1); for (let i = 0; i < 15; i++) s.addText('x', { left: 48, top: 48, width: 100, height: 30 });`,
        { maxCommands: 5 },
      ),
    ).rejects.toThrow(/MAX_COMMANDS_EXCEEDED/)

    const ref = getSdkReference('all')
    expect(ref.dts).toContain('addChart')
    expect(ref.dts).toContain('setNotes')
    expect(ref.dts).toContain('addIcon')
    expect(ref.dts).toContain('addImage')
    expect(ref.dts).toContain('duplicateSlide')
  }, 20_000)

  it('runs offline golden deck check, LibreOffice render, synthetic verdict protocol, author/coverage binding, and fail-closed patchDeck', async () => {
    const workDir = makeTempDir('ppt-v2-e2e-offline-')
    const cacheDir = join(workDir, 'render-cache')
    mkdirSync(cacheDir, { recursive: true, mode: 0o700 })

    const s1 = composeSlide({
      template: 'title',
      content: { title: 'PowerPoint MCP v2', subtitle: 'Autonomous quality-gated presentation engine' },
      themeOverride: { background: '#FFFFFF', text: '#EEEEEE' }, // Auto-fixed by constraint kernel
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
          { value: '7', label: 'Orthogonal Tools', detail: 'Down from 27 legacy tools' },
          { value: '100%', label: 'Pure JSON', detail: 'Typed errors & 1-based slides' },
          { value: '0', label: 'Runtime Deps', detail: 'Single bundled dist/index.cjs' },
        ],
      },
    })

    const pptxPath = join(workDir, 'golden-composed.pptx')
    const pptxBuf = await buildSyntheticPptx({
      slides: [s1.syntheticSlide, s2.syntheticSlide, s3.syntheticSlide],
    })
    writeFileSync(pptxPath, pptxBuf)

    const pool = new ConnectionPool()
    const bridge = new InProcessBridgeClient(pool)
    const server = new McpServer({ name: 'powerpoint-mcp', version: '2.0.0-test' })
    registerV2Tools(server, {
      bridge,
      serverVersion: '2.0.0-test',
      transportMode: 'in-memory',
      renderCacheDir: cacheDir,
    })

    const [clientTransport, serverTransport] = InMemoryTransport.createLinkedPair()
    const client = new Client({ name: 'test-e2e-client', version: '1.0.0' })
    await Promise.all([server.connect(serverTransport), client.connect(clientTransport)])

    // P2-14: Verify conservative destructiveHint annotations on deck_edit and deck_assets
    const listRes = await client.listTools()
    expect(listRes.tools.map((t) => t.name)).toEqual([...V2_TOOL_NAMES])
    expect(listRes.tools.find((t) => t.name === 'deck_status')?.annotations?.readOnlyHint).toBe(true)
    expect(listRes.tools.find((t) => t.name === 'deck_edit')?.annotations?.destructiveHint).toBe(true)
    expect(listRes.tools.find((t) => t.name === 'deck_assets')?.annotations?.destructiveHint).toBe(true)

    // P2-15: summary includes per-master themes[]; search supports regex: true
    const summary = parseToolJson(
      await client.callTool({ name: 'deck_read', arguments: { view: 'summary', target: { filePath: pptxPath } } }),
    )
    expect(summary.slideCount).toBe(3)
    expect(Array.isArray(summary.themes)).toBe(true)

    const regexSearch = parseToolJson(
      await client.callTool({
        name: 'deck_read',
        arguments: { view: 'search', target: { filePath: pptxPath }, query: 'Closed-Loop|Zero-Friction', regex: true },
      }),
    )
    expect(Number(regexSearch.matchCount)).toBeGreaterThanOrEqual(2)

    // LibreOffice check: require LibreOffice on Linux (fail loudly if absent instead of silently skipping!)
    const loVersion = await detectLibreOfficeVersion()
    if (process.platform === 'linux') {
      expect(loVersion).toBeTruthy()
    }
    if (!loVersion) {
      console.warn('UNVERIFIED_HOST: LibreOffice not installed on this host; skipping offline render assertions.')
    }

    // P2-15: deck_check generates visualReviewBundle (with verdictSchema) by default when Tier-1 has 0 errors
    const checkRes = parseToolJson(
      await client.callTool({
        name: 'deck_check',
        arguments: {
          mode: 'check',
          target: { filePath: pptxPath },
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
        coverage: string
        reviewedSlides: number[]
        verdictSchema: Record<string, unknown>
        images: Array<{ slide: number; path: string; annotatedPath?: string }>
      }
      expect(bundle.verdictSchema).toBeTruthy()
      expect(bundle.coverage).toBe('whole-deck')
      expect(bundle.reviewedSlides).toEqual([1, 2, 3])
      expect(bundle.images).toHaveLength(3)
      for (const img of bundle.images) {
        expect(isValidPngBuffer(readFileSync(img.path))).toBe(true)
        expect(img.annotatedPath && existsSync(img.annotatedPath)).toBe(true)
      }

      // Synthetic-verdict protocol test (NOTE: tests verdict validation/binding logic; actual visual
      // quality review is performed out-of-band by an independent Codex multimodal run).
      const syntheticPassCriteria = DEFAULT_VISUAL_RUBRIC.map((r) => ({
        id: r.id,
        passed: true,
        evidence: 'Synthetic protocol test fixture.',
      }))

      // P1-10: Spoofing authorModelFamily against issued bundle MUST be rejected!
      const spoofedAuthor = await client.callTool({
        name: 'deck_check',
        arguments: {
          mode: 'submitVerdict',
          target: { filePath: pptxPath },
          verdict: {
            bundleId: bundle.bundleId,
            deckRevision: bundle.deckRevision,
            authorModelFamily: 'claude',
            reviewerModelFamily: 'gemini',
            criteria: syntheticPassCriteria,
          },
        },
      })
      expect(spoofedAuthor.isError).toBe(true)
      expect(parseToolJson(spoofedAuthor).code).toBe('AUTHOR_FAMILY_MISMATCH')

      // P1-10: Partial-slide bundle (slides: [1] of 3) MUST NOT produce wholeDeckPassed: true!
      const partialCheck = parseToolJson(
        await client.callTool({
          name: 'deck_check',
          arguments: {
            mode: 'check',
            target: { filePath: pptxPath },
            slides: [1],
            authorModelFamily: 'gemini',
          },
        }),
      )
      const partialBundle = partialCheck.visualReviewBundle as {
        bundleId: string
        coverage: string
        reviewedSlides: number[]
      }
      expect(partialBundle.coverage).toBe('partial-slides')
      expect(partialBundle.reviewedSlides).toEqual([1])

      const partialVerdict = parseToolJson(
        await client.callTool({
          name: 'deck_check',
          arguments: {
            mode: 'submitVerdict',
            target: { filePath: pptxPath },
            verdict: {
              bundleId: partialBundle.bundleId,
              deckRevision: bundle.deckRevision,
              authorModelFamily: 'gemini',
              reviewerModelFamily: 'openai',
              criteria: syntheticPassCriteria,
            },
          },
        }),
      )
      expect(partialVerdict.coverage).toBe('partial-slides')
      expect(partialVerdict.wholeDeckPassed).toBe(false)

      // Whole-deck cross-family verdict records wholeDeckPassed: true
      const wholeVerdict = parseToolJson(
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
              criteria: syntheticPassCriteria,
            },
          },
        }),
      )
      expect(wholeVerdict.gateStatus).toBe('PASS')
      expect(wholeVerdict.wholeDeckPassed).toBe(true)

      // Mutating theme via patchDeck invalidates verdict & changes revision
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
          arguments: { mode: 'check', target: { filePath: pptxPath }, includeVisualBundle: false },
        }),
      )
      expect(afterPatch.currentVerdict).toBeNull()
    }

    await client.close()

    // P1-12: Offline patchDeck MUST fail closed when live discovery fails (IPC error or missing daemon on inPlace)
    const failingBridge = {
      ...bridge,
      mode: 'daemon' as const,
      async listPresentations() {
        throw new Error('IPC_ERROR: Daemon connection refused')
      },
      async invalidateVerdicts() {},
    } as unknown as BridgeClient

    const fcServer = new McpServer({ name: 'powerpoint-mcp-fc', version: '2.0.0-test' })
    registerV2Tools(fcServer, { bridge: failingBridge, serverVersion: '2.0.0-test', transportMode: 'in-memory' })
    const [fcC, fcS] = InMemoryTransport.createLinkedPair()
    const fcClient = new Client({ name: 'fc-client', version: '1.0.0' })
    await Promise.all([fcServer.connect(fcS), fcClient.connect(fcC)])

    const fcRes = await fcClient.callTool({
      name: 'deck_assets',
      arguments: {
        action: 'patchDeck',
        filePath: pptxPath,
        inPlace: true,
        ops: [{ op: 'hideSlide', slide: 1 }],
      },
    })
    expect(fcRes.isError).toBe(true)
    expect(parseToolJson(fcRes).code).toBe('LIVE_DISCOVERY_FAILED')
    await fcClient.close()
  }, 45_000)

  it('honestly represents unknown live backgrounds/themes and preserves COMMAND_OUTCOME_UNKNOWN + revision bump (P1-07, P1-08, P1-11)', async () => {
    const pool = new ConnectionPool()
    const bridge = new InProcessBridgeClient(pool)

    // 1. Live host with NO background color and NO getFileAsync -> MUST NOT fabricate #FFFFFF!
    const fakeWs = {
      readyState: 1,
      send: (raw: string) => {
        const msg = JSON.parse(raw) as { id: string; action: string; params: Record<string, unknown> }
        const code = String(msg.params.code ?? '')
        if (code.includes('getFileAsync') && !code.includes('outSlides')) {
          pool.handleResponse(msg.id, 'response', { supported: false })
          return
        }
        pool.handleResponse(msg.id, 'response', {
          slideWidth: 960,
          slideHeight: 540,
          layouts: [],
          slides: [
            {
              slide: 1,
              id: 's-1',
              layoutName: 'Blank',
              bgColor: null,
              bgFillType: null,
              shapes: [
                {
                  id: 'sh-1',
                  name: 'Text 1',
                  type: 'TextBox',
                  left: 60,
                  top: 60,
                  width: 400,
                  height: 50,
                  rotation: null,
                  zOrder: 0,
                  fillColor: null,
                  fillType: 'none',
                  text: 'Hello World',
                  font: { size: 20, color: '#000000', name: 'Arial' },
                },
              ],
            },
          ],
        })
      },
    } as unknown as WebSocket
    pool.add('honest-deck', { ws: fakeWs, ready: true, presentationId: 'honest-deck', filePath: null })

    const liveRes = await readLiveDeckModel(bridge, 'honest-deck')
    expect(liveRes.extractionMode).toBe('officejs-only')
    expect(liveRes.deck.themeResolved).toBe(false)
    expect(liveRes.deck.slides[0]?.background.kind).toBe('unknown')
    expect(liveRes.deck.slides[0]?.hiddenResolved).toBe(false)
    expect(liveRes.deck.slides[0]?.shapes[0]?.rotationResolved).toBe(false)

    // Tier-1 MUST emit unevaluated findings, NOT confirmed contrast/palette/font errors from guesses
    const report = lintDeckModel(liveRes.deck)
    expect(report.findings.some((f) => f.ruleId === 'contrast' && f.confidence === 'unevaluated')).toBe(true)
    expect(report.findings.some((f) => f.ruleId === 'palette' && f.confidence === 'unevaluated')).toBe(true)
    expect(report.findings.some((f) => f.ruleId === 'contrast' && f.confidence === 'confirmed')).toBe(false)

    // 2. Unknown mutation outcome (P1-11): preserves COMMAND_OUTCOME_UNKNOWN AND conservatively bumps revision!
    const dropPool = new ConnectionPool()
    const dropBridge = new InProcessBridgeClient(dropPool)
    const dropWs = {
      readyState: 1,
      send: (raw: string) => {
        const msg = JSON.parse(raw) as { id: string }
        // Simulate socket disconnect AFTER command was dispatched to host -> CommandOutcomeError('unknown')
        setImmediate(() => {
          dropPool.rejectPendingForSocket(dropWs as unknown as WebSocket)
        })
        void msg
      },
    } as unknown as WebSocket
    dropPool.add('drop-deck', { ws: dropWs, ready: true, presentationId: 'drop-deck', filePath: null })

    const dropServer = new McpServer({ name: 'drop-test', version: '2.0.0' })
    registerV2Tools(dropServer, { bridge: dropBridge, serverVersion: '2.0.0', transportMode: 'in-memory' })
    const [dcC, dcS] = InMemoryTransport.createLinkedPair()
    const dropClient = new Client({ name: 'drop-client', version: '1.0.0' })
    await Promise.all([dropServer.connect(dcS), dropClient.connect(dcC)])

    expect(await dropBridge.getRevision('drop-deck')).toBe(0)
    const unknownRes = await dropClient.callTool({
      name: 'deck_edit',
      arguments: {
        target: { presentationId: 'drop-deck' },
        expectedRevision: 0,
        skipLint: true,
        ops: [{ op: 'addSlide' }],
      },
    })
    expect(unknownRes.isError).toBe(true)
    const errJson = parseToolJson(unknownRes)
    expect(errJson.code).toBe('COMMAND_OUTCOME_UNKNOWN')
    expect(errJson.details as { outcome: string; safeToRetry: boolean; requiresFreshRead: boolean }).toEqual({
      outcome: 'unknown',
      safeToRetry: false,
      requiresFreshRead: true,
    })
    // Revision conservatively advanced from 0 -> 1 so old expectedRevision=0 cannot be reused!
    expect(await dropBridge.getRevision('drop-deck')).toBe(1)

    // Verify CommandOutcomeError('never-started') does NOT bump revision
    const neverBridge = Object.assign(Object.create(dropBridge) as object, {
      async executeTransaction() {
        throw new CommandOutcomeError('never-started', 'Socket was closed before dispatch')
      },
    }) as unknown as BridgeClient
    const nsServer = new McpServer({ name: 'ns-test', version: '2.0.0' })
    registerV2Tools(nsServer, { bridge: neverBridge, serverVersion: '2.0.0', transportMode: 'in-memory' })
    const [nsC, nsS] = InMemoryTransport.createLinkedPair()
    const nsClient = new Client({ name: 'ns-client', version: '1.0.0' })
    await Promise.all([nsServer.connect(nsS), nsClient.connect(nsC)])
    const nsRes = await nsClient.callTool({
      name: 'deck_edit',
      arguments: { ops: [{ op: 'addSlide' }] },
    })
    expect(parseToolJson(nsRes).code).toBe('COMMAND_NEVER_STARTED')
    expect((parseToolJson(nsRes).details as { safeToRetry: boolean }).safeToRetry).toBe(true)

    // P1-G: Uncertain OOXML mutation failure preserves COMMAND_OUTCOME_UNKNOWN, safeToRetry: false,
    // requiresFreshRead: true, AND reports the authoritative bumped revision!
    let ooxmlRev = 4
    const ooxmlUnknownBridge = Object.assign(Object.create(dropBridge) as object, {
      async listPresentations() {
        return [{ presentationId: 'ooxml-deck', filePath: null, revision: ooxmlRev }]
      },
      async getRevision() {
        return ooxmlRev
      },
      async sendCommand(_action: string, params: Record<string, unknown>) {
        const code = String(params.code ?? '')
        if (code.includes('slides.items.map((s) => String(s.id))')) {
          return { presentationId: 'ooxml-deck', revision: ooxmlRev, data: ['s-1'] }
        }
        // exportAsBase64 succeeds with a minimal valid single-slide zip
        const minBuf = await buildSyntheticPptx({ slides: [{ shapes: [] }] })
        return {
          presentationId: 'ooxml-deck',
          revision: ooxmlRev,
          data: { slideId: 's-1', slideIndex: 0, base64: minBuf.toString('base64') },
        }
      },
      async executeTransaction() {
        ooxmlRev += 1 // daemon conservatively bumped revision on uncertain mutation!
        throw new CommandOutcomeError('unknown', 'WebSocket dropped during OOXML reimport')
      },
    }) as unknown as BridgeClient
    const oxServer = new McpServer({ name: 'ox-test', version: '2.0.0' })
    registerV2Tools(oxServer, { bridge: ooxmlUnknownBridge, serverVersion: '2.0.0', transportMode: 'in-memory' })
    const [oxC, oxS] = InMemoryTransport.createLinkedPair()
    const oxClient = new Client({ name: 'ox-client', version: '1.0.0' })
    await Promise.all([oxServer.connect(oxS), oxClient.connect(oxC)])
    const oxRes = parseToolJson(
      await oxClient.callTool({
        name: 'deck_edit',
        arguments: {
          target: { presentationId: 'ooxml-deck' },
          expectedRevision: 4,
          skipLint: true,
          ops: [{ op: 'setNotes', slide: 1, text: 'Uncertain notes write' }],
        },
      }),
    )
    expect(oxRes.ok).toBe(false)
    expect(oxRes.errorCode).toBe('COMMAND_OUTCOME_UNKNOWN')
    expect(oxRes.safeToRetry).toBe(false)
    expect(oxRes.requiresFreshRead).toBe(true)
    expect(oxRes.numericRevision).toBe(5)
    expect((oxRes.failed as { code: string; safeToRetry: boolean; requiresFreshRead: boolean }).code).toBe(
      'COMMAND_OUTCOME_UNKNOWN',
    )
    expect((oxRes.failed as { safeToRetry: boolean }).safeToRetry).toBe(false)
    expect((oxRes.failed as { requiresFreshRead: boolean }).requiresFreshRead).toBe(true)
    expect((oxRes.unknownOutcome as Array<{ publicOpIndex: number }>).map((u) => u.publicOpIndex)).toEqual([0])

    // P1-G1: Ordinary post-dispatch cleanup error during OOXML reimport MUST ALSO return
    // COMMAND_OUTCOME_UNKNOWN, safeToRetry: false, requiresFreshRead: true, and bumped revision!
    let cleanupRev = 7
    const cleanupErrBridge = Object.assign(Object.create(dropBridge) as object, {
      async listPresentations() {
        return [{ presentationId: 'cleanup-deck', filePath: null, revision: cleanupRev }]
      },
      async getRevision() {
        return cleanupRev
      },
      async sendCommand(_action: string, params: Record<string, unknown>) {
        const code = String(params.code ?? '')
        if (code.includes('slides.items.map((s) => String(s.id))')) {
          return { presentationId: 'cleanup-deck', revision: cleanupRev, data: ['s-1'] }
        }
        const minBuf = await buildSyntheticPptx({ slides: [{ shapes: [] }] })
        return {
          presentationId: 'cleanup-deck',
          revision: cleanupRev,
          data: { slideId: 's-1', slideIndex: 0, base64: minBuf.toString('base64') },
        }
      },
      async executeTransaction() {
        cleanupRev += 1 // daemon bumped revision after post-insert cleanup failure
        throw new Error('Atomic reimport cleanup failed: expected 1 slides, got 2')
      },
    }) as unknown as BridgeClient
    const clServer = new McpServer({ name: 'cleanup-test', version: '2.0.0' })
    registerV2Tools(clServer, { bridge: cleanupErrBridge, serverVersion: '2.0.0', transportMode: 'in-memory' })
    const [clC, clS] = InMemoryTransport.createLinkedPair()
    const clClient = new Client({ name: 'cleanup-client', version: '1.0.0' })
    await Promise.all([clServer.connect(clS), clClient.connect(clC)])
    const clRes = parseToolJson(
      await clClient.callTool({
        name: 'deck_edit',
        arguments: {
          target: { presentationId: 'cleanup-deck' },
          expectedRevision: 7,
          skipLint: true,
          ops: [{ op: 'setNotes', slide: 1, text: 'Notes with cleanup failure' }],
        },
      }),
    )
    expect(clRes.ok).toBe(false)
    expect(clRes.errorCode).toBe('COMMAND_OUTCOME_UNKNOWN')
    expect(clRes.safeToRetry).toBe(false)
    expect(clRes.requiresFreshRead).toBe(true)
    expect(clRes.numericRevision).toBe(8)
    expect((clRes.unknownOutcome as Array<{ publicOpIndex: number }>).map((u) => u.publicOpIndex)).toEqual([0])

    // P1-NEW-01: Multi-operation uncertain Office.js segment after an earlier completed segment:
    // op 0 (setNotes) completes; ops 1, 2, 3 (addTextBox x3) are dispatched together and drop ->
    // ALL of [1, 2, 3] MUST appear in `unknownOutcome`, and ONLY genuinely undispatched op [4] in `unattempted`!
    let segRev = 10
    const multiSegBridge = Object.assign(Object.create(dropBridge) as object, {
      async listPresentations() {
        return [{ presentationId: 'seg-deck', filePath: null, revision: segRev }]
      },
      async getRevision() {
        return segRev
      },
      async sendCommand(_action: string, params: Record<string, unknown>) {
        const code = String(params.code ?? '')
        if (code.includes('slides.items.map((s) => String(s.id))')) {
          return { presentationId: 'seg-deck', revision: segRev, data: ['s-1'] }
        }
        const minBuf = await buildSyntheticPptx({ slides: [{ shapes: [] }] })
        return {
          presentationId: 'seg-deck',
          revision: segRev,
          data: { slideId: 's-1', slideIndex: 0, base64: minBuf.toString('base64') },
        }
      },
      async executeTransaction(req: { action: string }) {
        segRev += 1
        if (req.action === 'executeCode') {
          // Segment 1 (op 0: setNotes) succeeds
          return { presentationId: 'seg-deck', revision: segRev, data: { newSlideId: 's-1-new', slideCount: 1 } }
        }
        // Segment 2 (ops 1, 2, 3: executeBatch) drops mid-flight!
        throw new CommandOutcomeError('unknown', 'Connection dropped mid-batch')
      },
    }) as unknown as BridgeClient
    const segServer = new McpServer({ name: 'seg-test', version: '2.0.0' })
    registerV2Tools(segServer, { bridge: multiSegBridge, serverVersion: '2.0.0', transportMode: 'in-memory' })
    const [segC, segS] = InMemoryTransport.createLinkedPair()
    const segClient = new Client({ name: 'seg-client', version: '1.0.0' })
    await Promise.all([segServer.connect(segS), segClient.connect(segC)])
    const segRes = parseToolJson(
      await segClient.callTool({
        name: 'deck_edit',
        arguments: {
          target: { presentationId: 'seg-deck' },
          expectedRevision: 10,
          skipLint: true,
          ops: [
            { op: 'setNotes', slide: 1, text: 'Segment 1 notes' },
            { op: 'addTextBox', slide: 1, text: 'Box A', left: 48, top: 48, width: 200, height: 40 },
            { op: 'addTextBox', slide: 1, text: 'Box B', left: 48, top: 100, width: 200, height: 40 },
            { op: 'addTextBox', slide: 1, text: 'Box C', left: 48, top: 152, width: 200, height: 40 },
            { op: 'setNotes', slide: 1, text: 'Undispatched Segment 3 notes' },
          ],
        },
      }),
    )
    expect(segRes.ok).toBe(false)
    expect(segRes.errorCode).toBe('COMMAND_OUTCOME_UNKNOWN')
    expect(segRes.safeToRetry).toBe(false)
    expect(segRes.requiresFreshRead).toBe(true)
    expect(segRes.numericRevision).toBe(12)
    expect((segRes.completed as Array<{ publicOpIndex: number }>).map((c) => c.publicOpIndex)).toEqual([0])
    expect((segRes.unknownOutcome as Array<{ publicOpIndex: number }>).map((u) => u.publicOpIndex)).toEqual([1, 2, 3])
    expect((segRes.unattempted as Array<{ publicOpIndex: number }>).map((u) => u.publicOpIndex)).toEqual([4])

    // P1-NEW-01 (first segment): Uncertain FIRST multi-op segment (completed.length === 0) MUST ALSO
    // record all 3 dispatched ops in `unknownOutcome` and ONLY the undispatched later segment in `unattempted`!
    const firstSegRaw = await segClient.callTool({
      name: 'deck_edit',
      arguments: {
        target: { presentationId: 'seg-deck' },
        expectedRevision: 12,
        skipLint: true,
        ops: [
          { op: 'addTextBox', slide: 1, text: 'First Seg A', left: 48, top: 48, width: 200, height: 40 },
          { op: 'addTextBox', slide: 1, text: 'First Seg B', left: 48, top: 100, width: 200, height: 40 },
          { op: 'addTextBox', slide: 1, text: 'First Seg C', left: 48, top: 152, width: 200, height: 40 },
          { op: 'setNotes', slide: 1, text: 'Undispatched Segment 2 notes' },
        ],
      },
    })
    expect(firstSegRaw.isError).toBe(true)
    const firstSegRes = parseToolJson(firstSegRaw)
    expect(firstSegRes.ok).toBe(false)
    expect(firstSegRes.code).toBe('COMMAND_OUTCOME_UNKNOWN')
    expect(firstSegRes.errorCode).toBe('COMMAND_OUTCOME_UNKNOWN')
    expect(firstSegRes.safeToRetry).toBe(false)
    expect(firstSegRes.requiresFreshRead).toBe(true)
    expect((firstSegRes.completed as unknown[]).length).toBe(0)
    expect((firstSegRes.unknownOutcome as Array<{ publicOpIndex: number }>).map((u) => u.publicOpIndex)).toEqual([
      0, 1, 2,
    ])
    expect((firstSegRes.unattempted as Array<{ publicOpIndex: number }>).map((u) => u.publicOpIndex)).toEqual([3])

    // P1-NEW-01 (secondary IPC failure): If the daemon disconnects after an uncertain mutation AND
    // subsequent `invalidateVerdicts` fails with CommandOutcomeError('never-started'), BOTH `deck_edit`
    // and `deck_exec` MUST preserve COMMAND_OUTCOME_UNKNOWN, safeToRetry: false, and full accounting!
    let deadDaemonRev = 20
    const deadDaemonBridge = Object.assign(Object.create(dropBridge) as object, {
      async listPresentations() {
        return [{ presentationId: 'dead-daemon-deck', filePath: null, revision: deadDaemonRev }]
      },
      async getRevision() {
        throw new CommandOutcomeError('never-started', 'Daemon socket closed during getRevision')
      },
      async invalidateVerdicts() {
        throw new CommandOutcomeError('never-started', 'Daemon socket closed during invalidateVerdicts')
      },
      async sendCommand(_action: string, params: Record<string, unknown>) {
        const code = String(params.code ?? '')
        if (code.includes('slides.items.map((s) => String(s.id))')) {
          return { presentationId: 'dead-daemon-deck', revision: deadDaemonRev, data: ['s-1'] }
        }
        if (code.includes('slideWidth')) {
          return {
            presentationId: 'dead-daemon-deck',
            revision: deadDaemonRev,
            data: { slideWidth: 960, slideHeight: 540 },
          }
        }
        return { presentationId: 'dead-daemon-deck', revision: deadDaemonRev, data: null }
      },
      async executeTransaction() {
        deadDaemonRev += 1
        throw new CommandOutcomeError('unknown', 'Daemon disconnected mid-dispatch')
      },
    }) as unknown as BridgeClient
    const ddServer = new McpServer({ name: 'dd-test', version: '2.0.0' })
    registerV2Tools(ddServer, { bridge: deadDaemonBridge, serverVersion: '2.0.0', transportMode: 'in-memory' })
    const [ddC, ddS] = InMemoryTransport.createLinkedPair()
    const ddClient = new Client({ name: 'dd-client', version: '1.0.0' })
    await Promise.all([ddServer.connect(ddS), ddClient.connect(ddC)])

    const ddEditRaw = await ddClient.callTool({
      name: 'deck_edit',
      arguments: {
        target: { presentationId: 'dead-daemon-deck' },
        expectedRevision: 20,
        ops: [
          { op: 'addTextBox', slide: 1, text: 'A', left: 48, top: 48, width: 200, height: 40 },
          { op: 'addTextBox', slide: 1, text: 'B', left: 48, top: 100, width: 200, height: 40 },
          { op: 'setNotes', slide: 1, text: 'Later undispatched notes' },
        ],
      },
    })
    expect(ddEditRaw.isError).toBe(true)
    const ddEdit = parseToolJson(ddEditRaw)
    expect(ddEdit.code).toBe('COMMAND_OUTCOME_UNKNOWN')
    expect(ddEdit.safeToRetry).toBe(false)
    expect(ddEdit.requiresFreshRead).toBe(true)
    expect((ddEdit.unknownOutcome as Array<{ publicOpIndex: number }>).map((u) => u.publicOpIndex)).toEqual([0, 1])
    expect((ddEdit.unattempted as Array<{ publicOpIndex: number }>).map((u) => u.publicOpIndex)).toEqual([2])

    const ddExecRaw = await ddClient.callTool({
      name: 'deck_exec',
      arguments: {
        target: { presentationId: 'dead-daemon-deck' },
        expectedRevision: 21,
        script: `
          const s = deck.addSlide();
          s.addText('Hello', { left: 48, top: 48, width: 300, height: 40 });
          s.setNotes('Undispatched notes');
        `,
      },
    })
    expect(ddExecRaw.isError).toBe(true)
    const ddExec = parseToolJson(ddExecRaw)
    expect(ddExec.code).toBe('COMMAND_OUTCOME_UNKNOWN')
    expect(ddExec.safeToRetry).toBe(false)
    expect(ddExec.requiresFreshRead).toBe(true)
    expect((ddExec.unknownOutcome as Array<{ publicOpIndex: number }>).map((u) => u.publicOpIndex)).toEqual([0, 1])
    expect((ddExec.unattempted as Array<{ publicOpIndex: number }>).map((u) => u.publicOpIndex)).toEqual([2])

    await ddClient.close()
    await segClient.close()
    await clClient.close()
    await oxClient.close()
    await dropClient.close()
    await nsClient.close()
  })

  it('rejects inconsistent atomic OOXML exports and falls back cleanly to officejs-only (P2-NEW-02)', async () => {
    // Build a 2-slide OOXML archive while live Office.js reports only 1 slide -> slide-count mismatch!
    const twoSlideBuf = await buildSyntheticPptx({
      slides: [{ shapes: [] }, { shapes: [] }],
    })
    const makeInconsistentBridge = (payload: Record<string, unknown>) =>
      ({
        mode: 'in-process',
        async listPresentations() {
          return [{ presentationId: 'race-deck', filePath: null, revision: 3 }]
        },
        async sendCommand() {
          return { presentationId: 'race-deck', revision: 3, data: payload }
        },
        async executeTransaction() {
          throw new Error('unused')
        },
        async getRevision() {
          return 3
        },
        async bumpRevision() {
          return 4
        },
        async getDaemonInfo() {
          return null
        },
        async issueReviewBundle() {
          throw new Error('unused')
        },
        async submitVisualVerdict() {
          throw new Error('unused')
        },
        async getValidVerdict() {
          return null
        },
        async invalidateVerdicts() {},
      }) as unknown as BridgeClient

    // Case 1: ooxmlConsistent === false (slide ordering changed mid-export)
    const inconsistentFlagBridge = makeInconsistentBridge({
      slideWidth: 960,
      slideHeight: 540,
      canvasDimensionsResolved: true,
      layouts: [{ index: 0, masterIndex: 0, layoutIndexInMaster: 0, name: 'Blank' }],
      slides: [{ slide: 1, id: 's-1', layoutName: 'Blank', bgColor: '#FFFFFF', bgFillType: 'solid', shapes: [] }],
      ooxmlConsistent: false,
      ooxmlBase64: twoSlideBuf.toString('base64'),
    })
    const res1 = await readLiveDeckModel(inconsistentFlagBridge, 'race-deck')
    expect(res1.extractionMode).toBe('officejs-only')
    expect(res1.deck.slides).toHaveLength(1)

    // Case 2: ooxmlConsistent === true, but exported archive has 2 slides while Office.js snapshot has 1 slide
    const countMismatchBridge = makeInconsistentBridge({
      slideWidth: 960,
      slideHeight: 540,
      canvasDimensionsResolved: true,
      layouts: [{ index: 0, masterIndex: 0, layoutIndexInMaster: 0, name: 'Blank' }],
      slides: [{ slide: 1, id: 's-1', layoutName: 'Blank', bgColor: '#FFFFFF', bgFillType: 'solid', shapes: [] }],
      ooxmlConsistent: true,
      ooxmlBase64: twoSlideBuf.toString('base64'),
    })
    const res2 = await readLiveDeckModel(countMismatchBridge, 'race-deck')
    expect(res2.extractionMode).toBe('officejs-only')
    expect(res2.deck.slides).toHaveLength(1)
  })

  it('validates accumulated projected slide geometry, unresolved existing geometry, and CAS revision binding for compose (P1-E1)', async () => {
    const capturedExpectedRevisions: Array<number | undefined> = []
    let deckShapes: Array<Record<string, unknown>> = []
    let deckRev = 5

    const composeCheckBridge = {
      mode: 'in-process',
      async listPresentations() {
        return [{ presentationId: 'comp-deck', filePath: null, revision: deckRev }]
      },
      async getRevision() {
        return deckRev
      },
      async bumpRevision() {
        return ++deckRev
      },
      async getDaemonInfo() {
        return null
      },
      async issueReviewBundle() {
        throw new Error('unused')
      },
      async submitVisualVerdict() {
        throw new Error('unused')
      },
      async getValidVerdict() {
        return null
      },
      async invalidateVerdicts() {},
      async sendCommand(_action: string, params: Record<string, unknown>) {
        const code = String(params.code ?? '')
        if (code.includes('slides.items.map((s) => String(s.id))')) {
          return { presentationId: 'comp-deck', revision: deckRev, data: ['s-1'] }
        }
        return {
          presentationId: 'comp-deck',
          revision: deckRev,
          data: {
            slideWidth: 960,
            slideHeight: 540,
            canvasDimensionsResolved: true,
            layouts: [{ index: 0, masterIndex: 0, layoutIndexInMaster: 0, name: 'Blank' }],
            slides: [
              {
                slide: 1,
                id: 's-1',
                layoutName: 'Blank',
                bgColor: '#FFFFFF',
                bgFillType: 'solid',
                shapes: deckShapes,
              },
            ],
            ooxmlConsistent: false,
            ooxmlBase64: null,
          },
        }
      },
      async executeTransaction(req: { expectedRevision?: number }) {
        capturedExpectedRevisions.push(req.expectedRevision)
        deckRev += 1
        return {
          presentationId: 'comp-deck',
          revision: deckRev,
          data: { completed: [{ index: 0, op: 'setBackground' }], failed: null, unattempted: [] },
        }
      },
    } as unknown as BridgeClient

    const server = new McpServer({ name: 'compose-e1-test', version: '2.0.0' })
    registerV2Tools(server, { bridge: composeCheckBridge, serverVersion: '2.0.0', transportMode: 'in-memory' })
    const [cT, sT] = InMemoryTransport.createLinkedPair()
    const client = new Client({ name: 'compose-e1-client', version: '1.0.0' })
    await Promise.all([server.connect(sT), client.connect(cT)])

    // 1. Two compose ops targeting the SAME initially blank slide -> MUST reject with COMPOSE_LAYOUT_OVERFLOW
    const doubleCompose = await client.callTool({
      name: 'deck_edit',
      arguments: {
        target: { presentationId: 'comp-deck' },
        skipLint: true,
        ops: [
          { op: 'compose', slide: 1, template: 'bullets', content: { title: 'First', bullets: ['Point 1'] } },
          { op: 'compose', slide: 1, template: 'bullets', content: { title: 'Second', bullets: ['Point 2'] } },
        ],
      },
    })
    expect(doubleCompose.isError).toBe(true)
    expect(parseToolJson(doubleCompose).code).toBe('COMPOSE_LAYOUT_OVERFLOW')

    // 2. Preceding addTextBox followed by compose on the same initially blank slide -> MUST reject!
    const textThenCompose = await client.callTool({
      name: 'deck_edit',
      arguments: {
        target: { presentationId: 'comp-deck' },
        skipLint: true,
        ops: [
          { op: 'addTextBox', slide: 1, name: 'Banner', text: 'Header', left: 48, top: 48, width: 400, height: 60 },
          { op: 'compose', slide: 1, template: 'bullets', content: { title: 'Overlaps Banner', bullets: ['Item'] } },
        ],
      },
    })
    expect(textThenCompose.isError).toBe(true)
    expect(parseToolJson(textThenCompose).code).toBe('COMPOSE_LAYOUT_OVERFLOW')
    expect(String(parseToolJson(textThenCompose).message)).toContain('Banner')

    // 3. Existing slide with unresolved bounds -> MUST reject with COMPOSE_LAYOUT_UNVERIFIABLE
    deckShapes = [
      {
        id: 'sh-u',
        name: 'UnknownBoundsShape',
        type: 'GeometricShape',
        left: null,
        top: null,
        width: null,
        height: null,
        rotation: 0,
        zOrder: 0,
      },
    ]
    const unresolvedCompose = await client.callTool({
      name: 'deck_edit',
      arguments: {
        target: { presentationId: 'comp-deck' },
        skipLint: true,
        ops: [{ op: 'compose', slide: 1, template: 'title', content: { title: 'Blocked' } }],
      },
    })
    expect(unresolvedCompose.isError).toBe(true)
    expect(parseToolJson(unresolvedCompose).code).toBe('COMPOSE_LAYOUT_UNVERIFIABLE')

    // 4. Blank slide with caller omitting expectedRevision -> execution MUST CAS-bind the read snapshot revision (5)!
    deckShapes = []
    const boundCompose = parseToolJson(
      await client.callTool({
        name: 'deck_edit',
        arguments: {
          target: { presentationId: 'comp-deck' },
          skipLint: true,
          ops: [{ op: 'compose', slide: 1, template: 'title', content: { title: 'CAS Bound Title' } }],
        },
      }),
    )
    expect(boundCompose.ok).toBe(true)
    expect(capturedExpectedRevisions[0]).toBe(5)

    // 5. P1-E1: Rotated shape (90 deg) resized via setGeometry BEFORE compose -> unrotated width
    // increase extends VERTICALLY after rotation into title band and MUST reject with COMPOSE_LAYOUT_OVERFLOW!
    deckShapes = [
      {
        id: 'sh-rot',
        name: 'RotatedStrip',
        type: 'GeometricShape',
        left: 700,
        top: 60,
        width: 40,
        height: 40,
        rotation: 90,
        zOrder: 0,
      },
    ]
    const rotatedResizeCompose = await client.callTool({
      name: 'deck_edit',
      arguments: {
        target: { presentationId: 'comp-deck' },
        skipLint: true,
        ops: [
          { op: 'setGeometry', slide: 1, shapeId: 'sh-rot', width: 300 },
          { op: 'compose', slide: 1, template: 'title', content: { title: 'Collides After 90deg Resize' } },
        ],
      },
    })
    expect(rotatedResizeCompose.isError).toBe(true)
    expect(parseToolJson(rotatedResizeCompose).code).toBe('COMPOSE_LAYOUT_OVERFLOW')
    expect(String(parseToolJson(rotatedResizeCompose).message)).toContain('RotatedStrip')

    // 6. P1-E1: compose with `slideId` targets that exact existing slide without adding a new slide
    const bySlideIdComposed = composeSlide({
      template: 'title',
      slideId: 's-1',
      content: { title: 'Targets Existing Slide ID' },
    })
    expect(bySlideIdComposed.ops.some((o) => o.op === 'addSlide')).toBe(false)
    expect(bySlideIdComposed.ops.every((o) => 'slideId' in o && o.slideId === 's-1')).toBe(true)

    // 7. P1-E1: Missing geometry passing through ACTUAL LIVE_READ_DECK_CODE preserves null -> boundsResolved: false!
    const liveMissingGeomBridge = Object.assign(Object.create(composeCheckBridge) as object, {
      async sendCommand(_action: string, params: Record<string, unknown>) {
        const code = String(params.code ?? '')
        const mockCtx = {
          presentation: {
            pageSetup: { slideWidth: 960, slideHeight: 540, load() {} },
            slideMasters: { items: [], load() {} },
            slides: {
              items: [
                {
                  id: 's-1',
                  layout: { name: 'Blank', load() {} },
                  background: { fill: { foregroundColor: '#FFFFFF', type: 'Solid', load() {} }, load() {} },
                  shapes: {
                    items: [
                      {
                        id: 'sh-missing',
                        name: 'MissingGeomHostShape',
                        type: 'GeometricShape',
                        // Host omits left/top/width/height (undefined) — LIVE_READ_DECK_CODE MUST NOT coerce to 0!
                        left: undefined,
                        top: undefined,
                        width: undefined,
                        height: undefined,
                        rotation: 0,
                        load() {},
                      },
                    ],
                    load() {},
                  },
                  load() {},
                },
              ],
              load() {},
            },
            load() {},
          },
          async sync() {},
        }
        const result = await new AsyncFunction('context', 'Office', code)(mockCtx, {})
        return { presentationId: 'comp-deck', revision: deckRev, data: result }
      },
    }) as unknown as BridgeClient

    const liveExtracted = await readLiveDeckModel(liveMissingGeomBridge, 'comp-deck')
    expect(liveExtracted.deck.slides[0]!.shapes[0]!.boundsResolved).toBe(false)

    await client.close()
  })
})

// ---------------------------------------------------------------------------
// Suite 2: Real Detached Daemon + Multi-Client STDIO MCP + Faithful Add-in
//   Covers P1-02 (4:3 720x540 canvas), P1-03/04 (duplicateSlide, insertChart,
//   setNotes, insertImage), P1-08 (hybrid OOXML), P1-09 (cross-client daemon
//   verdicts), P2-13 (bounded daemon stop + restart), P2-16 (publicOpIndex).
// ---------------------------------------------------------------------------

describe('v2 E2E Suite 2: real detached daemon, multi-client STDIO MCP & faithful simulated add-in', () => {
  it('auto-spawns one shared daemon, honors 4:3 canvas, runs OOXML ops, shares verdicts across STDIO clients, and cleanly stops & restarts', async () => {
    expect(existsSync(DIST_CJS)).toBe(true)
    const runtimeDir = makeTempDir('ppt-v2-daemon-e2e-')
    const renderCacheDir = join(runtimeDir, 'renders')
    mkdirSync(renderCacheDir, { recursive: true, mode: 0o700 })
    const bridgePort = await getFreePort()
    const localPngPath = join(runtimeDir, 'sample-logo.png')
    writeFileSync(localPngPath, makeValidPngBuffer(64, 32))

    // Build a real 4:3 full-deck OOXML buffer for hybrid live-ooxml testing (P1-08)
    const fullDeckOoxmlBuffer = await buildSyntheticPptx({
      slideWidthPt: 720,
      slideHeightPt: 540,
      slides: [
        {
          backgroundHex: '#FFFFFF',
          shapes: [{ id: '2', name: 'Title 1', left: 48, top: 48, width: 624, height: 50, text: 'Live 4:3 Deck' }],
          notes: 'Original presenter notes from live OOXML.',
        },
      ],
    })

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
    let daemonPid = 0
    try {
      await Promise.all([client1.connect(transport1), client2.connect(transport2)])

      const [status1, status2] = await Promise.all([
        client1.callTool({ name: 'deck_status', arguments: { probeCapabilities: false } }),
        client2.callTool({ name: 'deck_status', arguments: { probeCapabilities: false } }),
      ])
      const layers1 = parseToolJson(status1).layers as Array<{ layer: string; status: string; detail: string }>
      const layers2 = parseToolJson(status2).layers as Array<{ layer: string; status: string; detail: string }>
      expect(layers1[1]?.detail).toBe(layers2[1]?.detail)
      expect(layers1[1]?.status).toBe('ok')

      // Capture daemon PID via --daemon-status
      const stJson = JSON.parse(
        execFileSync(process.execPath, [DIST_CJS, '--daemon-status'], { env: sharedEnv, encoding: 'utf8' }),
      ) as { running: boolean; daemon: { pid: number } }
      expect(stJson.running).toBe(true)
      daemonPid = stJson.daemon.pid

      // Connect faithful 4:3 (720x540) simulated add-in with hybrid live OOXML export enabled
      const sim = await connectSimulatedAddin(bridgePort, '/tmp/e2e-live-4x3.pptx', {
        slideWidth: 720,
        slideHeight: 540,
        supportsGetFileAsync: true,
        fullDeckOoxmlBuffer,
      })
      simWs = sim.ws

      const liveStatus = parseToolJson(await client1.callTool({ name: 'deck_status', arguments: {} }))
      expect(liveStatus.healthy).toBe(true)
      const presId = (liveStatus.presentations as Array<{ presentationId: string }>)[0]!.presentationId

      // P1-08: Hybrid live-ooxml extraction + live deck_read(view: 'xml')
      const hybridSummary = parseToolJson(
        await client1.callTool({
          name: 'deck_read',
          arguments: { view: 'summary', target: { presentationId: presId } },
        }),
      )
      expect(hybridSummary.extractionMode).toBe('live-ooxml+officejs')
      expect(hybridSummary.slideWidth).toBe(720)
      expect(hybridSummary.themeResolved).toBe(true)

      const liveXml = parseToolJson(
        await client1.callTool({
          name: 'deck_read',
          arguments: { view: 'xml', target: { presentationId: presId }, partPath: 'ppt/slides/slide1.xml' },
        }),
      )
      expect(liveXml.source).toBe('live-ooxml')
      expect(String(liveXml.xml)).toContain('Live 4:3 Deck')

      // P1-02 + P1-03 + P1-04: Compose chart slide + setNotes + duplicateSlide + insertImage on 4:3 (720x540) canvas!
      const editRes = parseToolJson(
        await client1.callTool({
          name: 'deck_edit',
          arguments: {
            target: { presentationId: presId },
            expectedRevision: 0,
            skipLint: true,
            ops: [
              {
                op: 'compose',
                template: 'card-grid',
                content: {
                  title: '4:3 Composed Slide',
                  cards: [
                    { title: 'Left', body: 'Fits 720pt width.' },
                    { title: 'Right', body: 'Zero overflow.' },
                  ],
                  notes: 'Speaker notes injected via OOXML.',
                },
              },
              {
                op: 'compose',
                template: 'chart',
                content: {
                  title: 'Native Chart Slide',
                  chart: {
                    type: 'column',
                    categories: ['Q1', 'Q2'],
                    series: [{ name: 'Revenue', values: [12, 18] }],
                  },
                },
              },
              { op: 'duplicateSlide', slide: 1 },
              {
                op: 'insertImage',
                slide: 1,
                source: localPngPath,
                sourceType: 'file',
                left: 48,
                top: 200,
                width: 120,
                height: 60,
              },
            ],
          },
        }),
      )
      expect(editRes.ok).toBe(true)
      // Verify 4:3 geometry was applied (all card-grid shapes fit strictly inside 720pt width, NOT 960pt!)
      const cardSlide = sim.slides.find((s) => s.shapes.some((sh) => sh.name === 'Card 2'))
      if (cardSlide) {
        for (const sh of cardSlide.shapes) {
          expect(sh.left + sh.width).toBeLessThanOrEqual(720 - 48 + 1)
        }
      }
      // Verify native chart XML was actually injected into the reimported slide's OOXML zip!
      const reimportedSlides = sim.slides.filter((s) => Boolean(s.exportedZipBase64))
      expect(reimportedSlides.length).toBeGreaterThanOrEqual(2)
      let foundRealChartXml = false
      let foundRealNotesXml = false
      for (const rs of reimportedSlides) {
        const z = await JSZip.loadAsync(rs.exportedZipBase64!, { base64: true })
        if (z.file('ppt/charts/chart1.xml')) {
          const chartXml = await z.file('ppt/charts/chart1.xml')!.async('string')
          if (chartXml.includes('Revenue') && chartXml.includes('<c:barChart>')) foundRealChartXml = true
        }
        if (z.file('ppt/notesSlides/notesSlide1.xml')) {
          const notesXml = await z.file('ppt/notesSlides/notesSlide1.xml')!.async('string')
          if (notesXml.includes('Speaker notes injected via OOXML')) foundRealNotesXml = true
        }
      }
      expect(foundRealChartXml).toBe(true)
      expect(foundRealNotesXml).toBe(true)
      expect(sim.slides[0]!.imagesInserted.length).toBe(1)

      // P1-A: Stable numeric slide references across deleteSlide + OOXML setNotes + subsequent Office.js op!
      // Snapshot current slide IDs: target slide 2 (`origSlide2Id`) MUST receive BOTH notes AND the textbox
      // even after slide 1 is deleted in an earlier segment and slide 2 is reimported with a new ID!
      expect(sim.slides.length).toBeGreaterThanOrEqual(3)
      const origSlide1Id = sim.slides[0]!.id
      const origSlide2ShapesBefore = sim.slides[1]!.shapes.length
      const origSlide3Id = sim.slides[2]!.id
      const origSlide3ShapesBefore = sim.slides[2]!.shapes.length
      const stableRefRes = parseToolJson(
        await client1.callTool({
          name: 'deck_edit',
          arguments: {
            target: { presentationId: presId },
            skipLint: true,
            ops: [
              { op: 'deleteSlide', slide: 1 },
              { op: 'setNotes', slide: 2, text: 'Notes pinned to original Slide B' },
              {
                op: 'addTextBox',
                slide: 2,
                name: 'PinnedBoxOnSlideB',
                text: 'Pinned to original Slide B after reimport',
                left: 48,
                top: 48,
                width: 300,
                height: 40,
              },
            ],
          },
        }),
      )
      expect(stableRefRes.ok).toBe(true)
      expect(sim.slides.some((s) => s.id === origSlide1Id)).toBe(false)
      // Original Slide B is now at index 0 (reimported with notes + PinnedBoxOnSlideB); original Slide C was NOT touched!
      const slideB = sim.slides[0]!
      expect(slideB.exportedZipBase64).toBeTruthy()
      const slideBZip = await JSZip.loadAsync(slideB.exportedZipBase64!, { base64: true })
      const slideBNotesXml = await slideBZip.file('ppt/notesSlides/notesSlide1.xml')!.async('string')
      expect(slideBNotesXml).toContain('Notes pinned to original Slide B')
      expect(slideB.shapes.some((sh) => sh.name === 'PinnedBoxOnSlideB')).toBe(true)
      const slideC = sim.slides.find((s) => s.id === origSlide3Id)
      expect(slideC).toBeDefined()
      expect(slideC!.shapes.length).toBe(origSlide3ShapesBefore)
      expect(slideC!.shapes.some((sh) => sh.name === 'PinnedBoxOnSlideB')).toBe(false)
      void origSlide2ShapesBefore

      // P2-C: Preparation failure on 2nd op in an undispatched segment accounts for BOTH op 0 and op 2 as unattempted!
      const prepFailRes = parseToolJson(
        await client1.callTool({
          name: 'deck_edit',
          arguments: {
            target: { presentationId: presId },
            skipLint: true,
            ops: [
              { op: 'addTextBox', slide: 1, text: 'Undispatched op 0', left: 48, top: 100, width: 200, height: 40 },
              {
                op: 'insertImage',
                slide: 1,
                source: join(runtimeDir, 'does-not-exist-image.png'),
                sourceType: 'file',
                left: 48,
                top: 200,
                width: 100,
                height: 50,
              },
              { op: 'addSlide' },
            ],
          },
        }),
      )
      expect(prepFailRes.ok).toBe(false)
      expect((prepFailRes.completed as unknown[]).length).toBe(0)
      expect((prepFailRes.failed as { publicOpIndex: number }).publicOpIndex).toBe(1)
      const prepUnattemptedIndices = (prepFailRes.unattempted as Array<{ publicOpIndex: number }>).map(
        (u) => u.publicOpIndex,
      )
      expect(prepUnattemptedIndices).toEqual([0, 2])

      // P1-E (live): Composing onto an occupied existing slide fails closed with COMPOSE_LAYOUT_OVERFLOW!
      const occupiedComposeRes = await client1.callTool({
        name: 'deck_edit',
        arguments: {
          target: { presentationId: presId },
          skipLint: true,
          ops: [
            {
              op: 'compose',
              slide: 1,
              template: 'bullets',
              content: { title: 'Colliding Compose', bullets: ['Overlaps PinnedBoxOnSlideB'] },
            },
          ],
        },
      })
      expect(occupiedComposeRes.isError).toBe(true)
      expect(parseToolJson(occupiedComposeRes).code).toBe('COMPOSE_LAYOUT_OVERFLOW')
      expect(String(parseToolJson(occupiedComposeRes).message)).toContain('PinnedBoxOnSlideB')

      // P2-16: Mixed compose + failing surgical op maps publicOpIndex & partiallyCompletedPublicOpIndices
      const partialMix = parseToolJson(
        await client1.callTool({
          name: 'deck_edit',
          arguments: {
            target: { presentationId: presId },
            skipLint: true,
            ops: [
              {
                op: 'compose',
                template: 'title',
                content: { title: 'Clean First Compose' },
              },
              { op: 'setText', slide: 1, shapeId: 'missing-id', text: 'Fails here' },
              { op: 'addSlide' },
            ],
          },
        }),
      )
      expect(partialMix.ok).toBe(false)
      expect((partialMix.failed as { publicOpIndex: number }).publicOpIndex).toBe(1)
      expect((partialMix.unattempted as Array<{ publicOpIndex: number }>)[0]?.publicOpIndex).toBe(2)

      // P1-09: Shared daemon VerdictStore — Client 1 issues visual bundle, Client 2 submits verdict!
      const c1Check = parseToolJson(
        await client1.callTool({
          name: 'deck_check',
          arguments: {
            mode: 'check',
            target: { presentationId: presId },
            includeVisualBundle: true,
            authorModelFamily: 'gemini',
            profile: { name: 'default', minFontSizePt: 10 },
          },
        }),
      )
      const c1Bundle = c1Check.visualReviewBundle as {
        bundleId: string
        deckRevision: string
        profileFingerprint?: string
      }
      expect(c1Bundle.bundleId).toBeTruthy()
      expect(c1Bundle.profileFingerprint).toBeTruthy()

      // Close Client 1 BEFORE Client 2 submits the verdict — proves review state lives in daemon, NOT Client 1!
      await client1.close()

      // P1-B: Attempting to submit verdict with a weaker/different Tier-1 profile MUST fail with PROFILE_MISMATCH!
      const c2WrongProfile = await client2.callTool({
        name: 'deck_check',
        arguments: {
          mode: 'submitVerdict',
          target: { presentationId: presId },
          profile: { name: 'default', minFontSizePt: 6, ruleSeverities: { contrast: 'off' } },
          verdict: {
            bundleId: c1Bundle.bundleId,
            deckRevision: c1Bundle.deckRevision,
            authorModelFamily: 'gemini',
            reviewerModelFamily: 'openai',
            criteria: DEFAULT_VISUAL_RUBRIC.map((r) => ({
              id: r.id,
              passed: true,
              evidence: 'Attempt under weaker profile must be rejected.',
            })),
          },
        },
      })
      expect(c2WrongProfile.isError).toBe(true)
      expect(parseToolJson(c2WrongProfile).code).toBe('PROFILE_MISMATCH')

      const c2Submit = parseToolJson(
        await client2.callTool({
          name: 'deck_check',
          arguments: {
            mode: 'submitVerdict',
            target: { presentationId: presId },
            profile: { name: 'default', minFontSizePt: 10 },
            verdict: {
              bundleId: c1Bundle.bundleId,
              deckRevision: c1Bundle.deckRevision,
              authorModelFamily: 'gemini',
              reviewerModelFamily: 'openai',
              criteria: DEFAULT_VISUAL_RUBRIC.map((r) => ({
                id: r.id,
                passed: true,
                evidence: 'Cross-client daemon verdict test.',
              })),
            },
          },
        }),
      )
      expect(c2Submit.gateStatus).toBe('PASS')
      expect(c2Submit.wholeDeckPassed).toBe(true)

      await client2.close()
      simWs.close()
      simWs = null

      // P2-13: Assert --daemon-stop actually terminates the daemon PID, releases socket & port, and allows clean restart!
      const stopRes = spawnSync(process.execPath, [DIST_CJS, '--daemon-stop'], { env: sharedEnv, encoding: 'utf8' })
      expect(stopRes.status).toBe(0)

      // Wait for daemon PID exit & bridge port release
      const portFree = await waitForPortBindable(bridgePort, 4_000)
      expect(portFree).toBe(true)

      const afterStopStatus = spawnSync(process.execPath, [DIST_CJS, '--daemon-status'], {
        env: sharedEnv,
        encoding: 'utf8',
      })
      expect(afterStopStatus.status).not.toBe(0)
      expect(existsSync(join(runtimeDir, 'bridge.sock'))).toBe(false)

      // Confirm clean restart on the exact same port & runtimeDir
      const restartTransport = new StdioClientTransport({
        command: process.execPath,
        args: [DIST_CJS, '--stdio', '--bridge'],
        env: sharedEnv,
        stderr: 'pipe',
      })
      const restartClient = new Client({ name: 'e2e-restart', version: '1.0.0' })
      await restartClient.connect(restartTransport)
      const restartStatus = JSON.parse(
        execFileSync(process.execPath, [DIST_CJS, '--daemon-status'], { env: sharedEnv, encoding: 'utf8' }),
      ) as { running: boolean; daemon: { pid: number } }
      expect(restartStatus.running).toBe(true)
      expect(restartStatus.daemon.pid).not.toBe(daemonPid)
      await restartClient.close()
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
      const cleanupStop = spawnSync(process.execPath, [DIST_CJS, '--daemon-stop'], { env: sharedEnv, encoding: 'utf8' })
      if (cleanupStop.status !== 0 && daemonPid > 0) {
        try {
          process.kill(daemonPid, 'SIGKILL')
        } catch {}
      }
    }
  }, 45_000)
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
