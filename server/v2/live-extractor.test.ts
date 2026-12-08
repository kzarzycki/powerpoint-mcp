import { describe, expect, it } from 'vitest'
import { LIVE_READ_DECK_CODE } from './live-extractor.ts'

const AsyncFunction = Object.getPrototypeOf(async () => {}).constructor

interface FakeShape {
  id: string
  name: string
  type: string
  placeholderType?: string
  text: string
}

/**
 * A host that batches like Office.js on PowerPoint for Mac: loading `placeholderFormat` of a shape
 * that is not a placeholder queues a failure, and the next `context.sync()` rejects the whole batch
 * with GeneralException, whatever try block the load was queued in.
 */
function createBatchingHost(shapes: FakeShape[]) {
  let failNextSync = false
  const noLoad = { load() {} }
  const shapeProxies = shapes.map((sh) => ({
    id: sh.id,
    name: sh.name,
    type: sh.type,
    left: 10,
    top: 10,
    width: 100,
    height: 20,
    rotation: 0,
    fill: { foregroundColor: null, type: 'NoFill', load() {} },
    placeholderFormat: {
      get type() {
        return sh.placeholderType
      },
      load() {
        if (sh.type !== 'Placeholder') failNextSync = true
      },
    },
    getTextFrameOrNullObject() {
      return {
        isNullObject: false,
        load() {},
        textRange: { text: sh.text, load() {}, font: { size: 18, load() {} } },
      }
    },
  }))
  const slide = {
    id: '256#0',
    load() {},
    layout: { name: 'Title Only', load() {} },
    background: { fill: { foregroundColor: '#FFFFFF', type: 'Solid', load() {} } },
    shapes: { items: shapeProxies, load() {} },
  }
  return {
    async sync() {
      if (failNextSync) {
        failNextSync = false
        throw Object.assign(new Error('GeneralException'), { code: 'GeneralException' })
      }
    },
    presentation: {
      slides: { items: [slide], load() {} },
      pageSetup: { slideWidth: 960, slideHeight: 540, load() {} },
      slideMasters: { items: [], ...noLoad },
    },
  }
}

describe('LIVE_READ_DECK_CODE on a host that fails a batch at sync', () => {
  it('reads a slide with a placeholder and an ordinary text box, and types only the placeholder', async () => {
    const context = createBatchingHost([
      { id: '2', name: 'Title 1', type: 'Placeholder', placeholderType: 'Title', text: 'Quarterly review' },
      { id: '3', name: 'TextBox 2', type: 'TextBox', text: 'Revenue grew' },
    ])

    const run = new AsyncFunction('context', 'PowerPoint', LIVE_READ_DECK_CODE)
    const result = await run(context, {})

    const shapes = result.slides[0].shapes
    expect(shapes.map((s: { name: string }) => s.name)).toEqual(['Title 1', 'TextBox 2'])
    expect(shapes[0].placeholderType).toBe('Title')
    expect(shapes[1].placeholderType).toBeNull()
    expect(shapes.map((s: { text: string }) => s.text)).toEqual(['Quarterly review', 'Revenue grew'])
  })
})
