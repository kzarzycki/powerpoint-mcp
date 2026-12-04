import { readFileSync } from 'node:fs'
import { join } from 'node:path'
import { runInNewContext } from 'node:vm'
import { describe, expect, it } from 'vitest'

interface Harness {
  context: Record<string, unknown>
  sockets: FakeSocket[]
  timers: Map<number, () => void>
  delays: number[]
  status: { textContent: string; className: string }
  ready: (info?: Record<string, string>) => void
  runTimer: () => void
}

class FakeSocket {
  onopen: (() => void) | null = null
  onclose: (() => void) | null = null
  onerror: ((error: unknown) => void) | null = null
  onmessage: ((event: { data: string }) => void) | null = null
  sent: string[] = []

  send(message: string): void {
    this.sent.push(message)
  }
  open(): void {
    this.onopen?.()
  }
  close(): void {
    this.onclose?.()
  }
}

const JITTER = 0.25

function harness(): Harness {
  const sockets: FakeSocket[] = []
  const timers = new Map<number, () => void>()
  const delays: number[] = []
  let nextTimer = 1
  let ready: ((info?: Record<string, string>) => void) | undefined
  const status = { textContent: '', className: '' }
  const document = { getElementById: (id: string) => (id === 'status' ? status : { textContent: '', className: '' }) }
  const office = {
    onReady: (callback: (info?: Record<string, string>) => void) => {
      ready = callback
    },
    context: {
      document: { url: 'file:///disposable.pptx', settings: { set: () => undefined, saveAsync: () => undefined } },
      requirements: { isSetSupported: () => false },
    },
    addin: { setStartupBehavior: () => undefined },
    StartupBehavior: { load: 'load' },
  }
  const context: Record<string, unknown> = {
    Office: office,
    WebSocket: class extends FakeSocket {
      constructor() {
        super()
        sockets.push(this)
      }
    },
    window: { location: { protocol: 'http:', host: 'localhost:8080', origin: 'http://localhost:8080' } },
    document,
    console: { log: () => undefined, error: () => undefined },
    Math: Object.assign(Object.create(Math), { random: () => JITTER }),
    setTimeout: (callback: () => void, delay: number) => {
      const id = nextTimer++
      timers.set(id, callback)
      delays.push(delay)
      return id
    },
    clearTimeout: (id: number) => {
      timers.delete(id)
    },
    PowerPoint: undefined,
  }
  const source = readFileSync(join(process.cwd(), 'addin/app.js'), 'utf8')
  runInNewContext(source, context)
  return {
    context,
    sockets,
    timers,
    delays,
    status,
    ready: (info = { host: 'PowerPoint', platform: 'mac' }) => ready?.(info),
    runTimer: () => {
      const [id, callback] = timers.entries().next().value ?? []
      if (id !== undefined) timers.delete(id)
      callback?.()
    },
  }
}

describe('add-in WebSocket ownership', () => {
  it.each([
    [
      'Office ready before fallback',
      (h: Harness) => {
        h.ready()
        h.runTimer()
      },
    ],
    [
      'Office ready after fallback',
      (h: Harness) => {
        h.runTimer()
        h.ready()
      },
    ],
    [
      'plain browser without ready callback',
      (h: Harness) => {
        h.runTimer()
      },
    ],
  ])('%s opens one socket', (_name, setup) => {
    const h = harness()
    setup(h)
    expect(h.sockets).toHaveLength(1)
  })

  it('does not add a socket while one is connecting or open', () => {
    const h = harness()
    h.runTimer()
    const connect = h.context.connect as () => void
    connect()
    h.sockets[0].open()
    connect()
    expect(h.sockets).toHaveLength(1)
  })

  it('keeps Connected when Office ready fires after the fallback socket opened', () => {
    const h = harness()
    h.runTimer()
    h.sockets[0].open()
    h.ready()
    expect(h.status.className).toBe('status connected')
    expect(h.sockets).toHaveLength(1)
  })

  it('uses exponential backoff plus jitter, caps before jitter, and resets after open', () => {
    const h = harness()
    h.runTimer()
    const jitter = Math.floor(JITTER * 1000)
    const expected = [500, 1000, 2000, 4000, 8000, 16000, 30000].map((delay) => delay + jitter)
    for (const delay of expected) {
      h.sockets.at(-1)?.close()
      expect(h.delays.at(-1)).toBe(delay)
      h.runTimer()
    }
    h.sockets.at(-1)?.open()
    h.sockets.at(-1)?.close()
    expect(h.delays.at(-1)).toBe(500 + jitter)
    h.runTimer()
    expect(h.sockets).toHaveLength(expected.length + 2)
  })

  it('cancels the pending reconnect timer when connect runs first', () => {
    const h = harness()
    h.runTimer()
    h.sockets[0].close()
    expect(h.timers.size).toBe(1)
    const connect = h.context.connect as () => void
    connect()
    expect(h.timers.size).toBe(0)
    expect(h.sockets).toHaveLength(2)
  })

  it('ignores a captured stale timer after a replacement socket exists', () => {
    const h = harness()
    h.runTimer()
    h.sockets[0].close()
    const stale = [...h.timers.values()].at(-1)
    const connect = h.context.connect as () => void
    connect()
    stale?.()
    expect(h.sockets).toHaveLength(2)
  })
})

describe('add-in getCapabilities & executeBatch', () => {
  it('probes PowerPointApi capability sets without calling PowerPoint.run', () => {
    const h = harness()
    h.runTimer()
    const sock = h.sockets[0]!
    // Mock WebSocket.OPEN constant
    ;(h.context.WebSocket as unknown as { OPEN: number }).OPEN = 1
    ;(sock as unknown as { readyState: number }).readyState = 1
    sock.open()

    sock.onmessage?.({ data: JSON.stringify({ type: 'command', id: 'cap-1', action: 'getCapabilities', params: {} }) })
    const reply = JSON.parse(sock.sent.at(-1)!)
    expect(reply.type).toBe('response')
    expect(reply.id).toBe('cap-1')
    expect(reply.data).toHaveProperty('PowerPointApi_1.8', false)
    expect(reply.data).toHaveProperty('PowerPointApi_1.10', false)
  })

  it('executes a batch and reports completed, failed, and unattempted ops on partial failure', async () => {
    const h = harness()
    h.runTimer()
    const sock = h.sockets[0]!
    ;(h.context.WebSocket as unknown as { OPEN: number }).OPEN = 1
    ;(sock as unknown as { readyState: number }).readyState = 1

    const createdShapes: Array<{ id: string; name: string; text?: string; fillColor?: string }> = []
    const fakeSlide = {
      id: 's-1',
      shapes: {
        items: createdShapes,
        load: () => undefined,
        addTextBox: (text: string) => {
          const sh = {
            id: `sh-${createdShapes.length + 1}`,
            name: 'TextBox',
            text,
            fill: {
              setSolidColor: (c: string) => {
                sh.fillColor = c
              },
            },
            fillColor: '',
            textFrame: { textRange: { text, font: {} } },
            load: () => undefined,
          }
          createdShapes.push(sh)
          return sh
        },
      },
    }
    h.context.PowerPoint = {
      run: async (fn: (ctx: unknown) => Promise<unknown>) =>
        fn({
          presentation: {
            slides: { items: [fakeSlide], load: () => undefined },
          },
          sync: async () => undefined,
        }),
    }

    sock.open()
    sock.onmessage?.({
      data: JSON.stringify({
        type: 'command',
        id: 'batch-1',
        action: 'executeBatch',
        params: {
          ops: [
            { op: 'addTextBox', slide: 1, text: 'Hello', left: 48, top: 48, width: 300, height: 50, name: 'Title' },
            { op: 'setText', slide: 1, shapeId: 'missing-id', text: 'Boom' },
            { op: 'addTextBox', slide: 1, text: 'Never runs', left: 48, top: 120, width: 300, height: 50 },
          ],
        },
      }),
    })

    await new Promise((r) => setTimeout(r, 20))
    const reply = JSON.parse(sock.sent.at(-1)!)
    expect(reply.type).toBe('response')
    expect(reply.id).toBe('batch-1')
    expect(reply.data.completed).toHaveLength(1)
    expect(reply.data.completed[0].shapeId).toBe('sh-1')
    expect(reply.data.failed.index).toBe(1)
    expect(reply.data.failed.message).toContain('missing-id')
    expect(reply.data.unattempted).toEqual([2])
  })

  it('resolves numeric slide references to stable slideIds across deleteSlide and pre-validates deleteShapes atomically', async () => {
    const h = harness()
    h.runTimer()
    const sock = h.sockets[0]!
    ;(h.context.WebSocket as unknown as { OPEN: number }).OPEN = 1
    ;(sock as unknown as { readyState: number }).readyState = 1

    const deletedShapeLog: string[] = []
    const makeFakeSlide = (id: string, shapeIds: string[]) => {
      const shapes = shapeIds.map((sid) => ({
        id: sid,
        name: `Shape ${sid}`,
        textFrame: { textRange: { text: '', font: {} } },
        delete: () => {
          deletedShapeLog.push(`${id}:${sid}`)
        },
        load: () => undefined,
      }))
      const slide = {
        id,
        deleted: false,
        delete: () => {
          slide.deleted = true
          const idx = slideList.indexOf(slide)
          if (idx >= 0) slideList.splice(idx, 1)
        },
        shapes: {
          items: shapes,
          load: () => undefined,
        },
      }
      return slide
    }

    const s1 = makeFakeSlide('s-1', ['sh-1'])
    const s2 = makeFakeSlide('s-2', ['sh-2'])
    const s3 = makeFakeSlide('s-3', ['sh-3'])
    const slideList = [s1, s2, s3]

    h.context.PowerPoint = {
      run: async (fn: (ctx: unknown) => Promise<unknown>) =>
        fn({
          presentation: {
            slides: { items: slideList, load: () => undefined },
          },
          sync: async () => undefined,
        }),
    }

    sock.open()

    // P1-06: Delete slide 1, then edit numeric slide 2 -> must still target original s-2 (NOT s-3!)
    sock.onmessage?.({
      data: JSON.stringify({
        type: 'command',
        id: 'batch-stable-id',
        action: 'executeBatch',
        params: {
          ops: [
            { op: 'deleteSlide', slide: 1 },
            { op: 'setText', slide: 2, shapeId: 'sh-2', text: 'Updated S2' },
          ],
        },
      }),
    })
    await new Promise((r) => setTimeout(r, 20))
    const reply1 = JSON.parse(sock.sent.at(-1)!)
    expect(reply1.type).toBe('response')
    expect(reply1.data.failed).toBeNull()
    expect(reply1.data.completed).toHaveLength(2)
    expect(s2.shapes.items[0]!.textFrame.textRange.text).toBe('Updated S2')

    // P1-07: deleteShapes with one valid and one missing shapeId must delete ZERO shapes
    sock.onmessage?.({
      data: JSON.stringify({
        type: 'command',
        id: 'batch-atomic-del',
        action: 'executeBatch',
        params: {
          ops: [{ op: 'deleteShapes', slide: 1, shapeIds: ['sh-2', 'nonexistent'] }],
        },
      }),
    })
    await new Promise((r) => setTimeout(r, 20))
    const reply2 = JSON.parse(sock.sent.at(-1)!)
    expect(reply2.type).toBe('response')
    expect(reply2.data.failed).not.toBeNull()
    expect(deletedShapeLog).toEqual([])
  })

  it('tracks distinct $created:N slide refs across interleaved addSlide calls and supports duplicateSlide (P1-05)', async () => {
    const h = harness()
    h.runTimer()
    const sock = h.sockets[0]!
    ;(h.context.WebSocket as unknown as { OPEN: number }).OPEN = 1
    ;(sock as unknown as { readyState: number }).readyState = 1

    let nextId = 2
    const makeSlide = (id: string) => {
      const s = {
        id,
        bgColor: null as string | null,
        background: {
          fill: {
            setSolidColor(c: string) {
              s.bgColor = c
            },
          },
        },
        exportAsBase64: () => ({ value: `b64-of-${id}` }),
        shapes: { items: [], load: () => undefined },
      }
      return s
    }
    const slideList = [makeSlide('s-1')]

    h.context.PowerPoint = {
      run: async (fn: (ctx: unknown) => Promise<unknown>) =>
        fn({
          presentation: {
            slides: {
              items: slideList,
              load: () => undefined,
              add: () => {
                slideList.push(makeSlide(`s-${nextId++}`))
              },
            },
            insertSlidesFromBase64: () => {
              slideList.push(makeSlide(`s-dup-${nextId++}`))
            },
          },
          sync: async () => undefined,
        }),
    }

    sock.open()
    sock.onmessage?.({
      data: JSON.stringify({
        type: 'command',
        id: 'batch-multi-created',
        action: 'executeBatch',
        params: {
          ops: [
            { op: 'addSlide', refId: '$created:0' },
            { op: 'addSlide', refId: '$created:1' },
            { op: 'setBackground', slideId: '$created:0', color: '#FFFFFF' },
            { op: 'setBackground', slideId: '$created:1', color: '#000000' },
            { op: 'duplicateSlide', slideId: '$created:0', refId: '$created:2' },
            { op: 'setBackground', slideId: '$created:2', color: '#4472C4' },
          ],
        },
      }),
    })

    await new Promise((r) => setTimeout(r, 20))
    const reply = JSON.parse(sock.sent.at(-1)!)
    expect(reply.type).toBe('response')
    expect(reply.data.failed).toBeNull()
    expect(reply.data.completed).toHaveLength(6)
    expect(slideList[1]!.bgColor).toBe('#FFFFFF')
    expect(slideList[2]!.bgColor).toBe('#000000')
    expect(slideList[3]!.bgColor).toBe('#4472C4')
  })

  it('insertImage fails closed with UNSUPPORTED_HOST when goToByIdAsync is unavailable (P1-F)', async () => {
    const h = harness()
    h.runTimer()
    const sock = h.sockets[0]!
    ;(h.context.WebSocket as unknown as { OPEN: number }).OPEN = 1
    ;(sock as unknown as { readyState: number }).readyState = 1

    const insertedCalls: unknown[] = []
    h.context.Office = {
      CoercionType: { Image: 'image' },
      GoToType: { Index: 'index' },
      AsyncResultStatus: { Succeeded: 'succeeded', Failed: 'failed' },
      context: {
        document: {
          setSelectedDataAsync: (...args: unknown[]) => {
            insertedCalls.push(args)
          },
          // Intentionally omit goToByIdAsync
        },
      },
    }
    const slideList = [{ id: 's-1', shapes: { items: [], load: () => undefined } }]
    h.context.PowerPoint = {
      run: async (fn: (ctx: unknown) => Promise<unknown>) =>
        fn({
          presentation: {
            slides: { items: slideList, load: () => undefined },
          },
          sync: async () => undefined,
        }),
    }

    sock.open()
    sock.onmessage?.({
      data: JSON.stringify({
        type: 'command',
        id: 'batch-img-no-nav',
        action: 'executeBatch',
        params: {
          ops: [{ op: 'insertImage', slide: 1, base64Data: 'AAAA', left: 10, top: 10, width: 50, height: 50 }],
        },
      }),
    })

    await new Promise((r) => setTimeout(r, 20))
    const reply = JSON.parse(sock.sent.at(-1)!)
    expect(reply.type).toBe('response')
    expect(reply.data.failed).not.toBeNull()
    expect(String(reply.data.failed.message)).toContain('UNSUPPORTED_HOST')
    expect(insertedCalls).toHaveLength(0)
  })

  it('insertImage handles navigation failure, verified non-selected target slide insertion, and target mismatch (P1-F)', async () => {
    const h = harness()
    h.runTimer()
    const sock = h.sockets[0]!
    ;(h.context.WebSocket as unknown as { OPEN: number }).OPEN = 1
    ;(sock as unknown as { readyState: number }).readyState = 1

    let activeSlideIndex = 1 // currently on slide 1, NOT slide 2
    let navShouldFail = true
    let wrongSlideBug = false
    const slide1Shapes: Array<{ id: string }> = []
    const slide2Shapes: Array<{ id: string }> = []
    const slideList = [
      { id: 's-1', shapes: { items: slide1Shapes, load: () => undefined } },
      { id: 's-2', shapes: { items: slide2Shapes, load: () => undefined } },
    ]
    h.context.Office = {
      CoercionType: { Image: 'image' },
      GoToType: { Index: 'index' },
      AsyncResultStatus: { Succeeded: 'succeeded', Failed: 'failed' },
      context: {
        document: {
          goToByIdAsync: (idx: number, _type: string, cb: (r: unknown) => void) => {
            if (navShouldFail) {
              cb({ status: 'failed', error: { message: 'Slide navigation denied' } })
              return
            }
            activeSlideIndex = idx
            cb({ status: 'succeeded' })
          },
          setSelectedDataAsync: (_b64: string, _opts: unknown, cb: (r: unknown) => void) => {
            if (wrongSlideBug) {
              slide1Shapes.push({ id: `pic-wrong-${slide1Shapes.length + 1}` })
            } else if (activeSlideIndex === 2) {
              slide2Shapes.push({ id: `pic-s2-${slide2Shapes.length + 1}` })
            } else {
              slide1Shapes.push({ id: `pic-s1-${slide1Shapes.length + 1}` })
            }
            cb({ status: 'succeeded' })
          },
        },
      },
    }
    h.context.PowerPoint = {
      run: async (fn: (ctx: unknown) => Promise<unknown>) =>
        fn({
          presentation: { slides: { items: slideList, load: () => undefined } },
          sync: async () => undefined,
        }),
    }

    sock.open()

    // 1. Navigation failure -> TARGET_SLIDE_NAVIGATION_FAILED (no insertion)
    sock.onmessage?.({
      data: JSON.stringify({
        type: 'command',
        id: 'img-nav-fail',
        action: 'executeBatch',
        params: { ops: [{ op: 'insertImage', slide: 2, base64Data: 'AAAA' }] },
      }),
    })
    await new Promise((r) => setTimeout(r, 20))
    const r1 = JSON.parse(sock.sent.at(-1)!)
    expect(String(r1.data.failed.message)).toContain('TARGET_SLIDE_NAVIGATION_FAILED')
    expect(slide1Shapes).toHaveLength(0)
    expect(slide2Shapes).toHaveLength(0)

    // 2. Successful navigation + verified insertion on non-selected slide 2
    navShouldFail = false
    sock.onmessage?.({
      data: JSON.stringify({
        type: 'command',
        id: 'img-ok',
        action: 'executeBatch',
        params: { ops: [{ op: 'insertImage', slide: 2, base64Data: 'AAAA' }] },
      }),
    })
    await new Promise((r) => setTimeout(r, 20))
    const r2 = JSON.parse(sock.sent.at(-1)!)
    expect(r2.data.failed).toBeNull()
    expect(r2.data.completed[0].slideId).toBe('s-2')
    expect(r2.data.completed[0].shapeId).toBe('pic-s2-1')
    expect(r2.data.completed[0].verifiedOnTargetSlide).toBe(true)

    // 3. Selection-based insertion lands on wrong slide -> IMAGE_INSERT_TARGET_MISMATCH
    wrongSlideBug = true
    sock.onmessage?.({
      data: JSON.stringify({
        type: 'command',
        id: 'img-mismatch',
        action: 'executeBatch',
        params: { ops: [{ op: 'insertImage', slide: 2, base64Data: 'AAAA' }] },
      }),
    })
    await new Promise((r) => setTimeout(r, 20))
    const r3 = JSON.parse(sock.sent.at(-1)!)
    expect(String(r3.data.failed.message)).toContain('IMAGE_INSERT_TARGET_MISMATCH')
  })

  it('addTable passes uniformCellProperties, applies font via table.getCell/cell.body, and rejects hosts without table typography (P1-E2)', async () => {
    const h = harness()
    h.runTimer()
    const sock = h.sockets[0]!
    ;(h.context.WebSocket as unknown as { OPEN: number }).OPEN = 1
    ;(sock as unknown as { readyState: number }).readyState = 1

    const cellFonts: Array<{ size?: number; color?: string; name?: string }> = []
    let capturedAddOptions: Record<string, unknown> | null = null
    let tableMode: 'supported' | 'no-getCell' | 'no-cell-font' = 'supported'
    const slideList = [
      {
        id: 's-1',
        shapes: {
          items: [],
          load: () => undefined,
          addTable: (rows: number, cols: number, options?: Record<string, unknown>) => {
            capturedAddOptions = options ?? null
            if (tableMode === 'no-getCell') {
              return { id: 'tbl-2', name: 'Table 2', load: () => undefined, table: {} }
            }
            const grid = Array.from({ length: rows }, () =>
              Array.from({ length: cols }, () => {
                if (tableMode === 'no-cell-font') {
                  return { isNullObject: false, load: () => undefined, body: { text: '' } }
                }
                const font: { size?: number; color?: string; name?: string } = {}
                cellFonts.push(font)
                return { isNullObject: false, load: () => undefined, body: { text: '', font } }
              }),
            )
            return {
              id: 'tbl-1',
              name: 'Table 1',
              load: () => undefined,
              table: { getCell: (r: number, c: number) => grid[r]![c]! },
            }
          },
        },
      },
    ]
    h.context.PowerPoint = {
      run: async (fn: (ctx: unknown) => Promise<unknown>) =>
        fn({
          presentation: { slides: { items: slideList, load: () => undefined } },
          sync: async () => undefined,
        }),
    }

    sock.open()
    const sendTableOp = (id: string) =>
      sock.onmessage?.({
        data: JSON.stringify({
          type: 'command',
          id,
          action: 'executeBatch',
          params: {
            ops: [
              {
                op: 'addTable',
                slide: 1,
                rows: 2,
                cols: 2,
                left: 48,
                top: 120,
                width: 800,
                height: 120,
                values: [
                  ['H1', 'H2'],
                  ['A', 'B'],
                ],
                font: { size: 14, color: '#000000', name: 'Calibri' },
              },
            ],
          },
        }),
      })

    // 1. Supported host: passes uniformCellProperties.font AND applies cell.body.font to all 4 cells
    sendTableOp('tbl-font-ok')
    await new Promise((r) => setTimeout(r, 20))
    const reply = JSON.parse(sock.sent.at(-1)!)
    expect(reply.data.failed).toBeNull()
    expect(reply.data.completed[0].fontApplied).toEqual({ size: 14, color: '#000000', name: 'Calibri' })
    expect(
      (capturedAddOptions as { uniformCellProperties?: { font?: unknown } } | null)?.uniformCellProperties?.font,
    ).toEqual({
      size: 14,
      color: '#000000',
      name: 'Calibri',
    })
    expect(cellFonts).toHaveLength(4)
    for (const f of cellFonts) {
      expect(f).toEqual({ size: 14, color: '#000000', name: 'Calibri' })
    }

    // 2. Host missing table.getCell -> MUST fail closed with UNSUPPORTED_TABLE_TYPOGRAPHY
    tableMode = 'no-getCell'
    sendTableOp('tbl-font-no-getcell')
    await new Promise((r) => setTimeout(r, 20))
    const replyNoGetCell = JSON.parse(sock.sent.at(-1)!)
    expect(replyNoGetCell.data.completed).toHaveLength(0)
    expect(String(replyNoGetCell.data.failed.message)).toContain('UNSUPPORTED_TABLE_TYPOGRAPHY')

    // 3. Host exposing cells without font/body.font -> MUST fail closed with UNSUPPORTED_TABLE_TYPOGRAPHY
    tableMode = 'no-cell-font'
    sendTableOp('tbl-font-no-cell-font')
    await new Promise((r) => setTimeout(r, 20))
    const replyNoCellFont = JSON.parse(sock.sent.at(-1)!)
    expect(replyNoCellFont.data.completed).toHaveLength(0)
    expect(String(replyNoCellFont.data.failed.message)).toContain('UNSUPPORTED_TABLE_TYPOGRAPHY')
  })
})
