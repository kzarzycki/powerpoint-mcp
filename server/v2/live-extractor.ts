import { createHash } from 'node:crypto'
import { existsSync, realpathSync } from 'node:fs'
import { resolve } from 'node:path'
import type { BridgeClient } from './daemon.ts'
import {
  DEFAULT_THEME,
  type DeckModel,
  DeckModelSchema,
  type LayoutModel,
  normalizeHex,
  type ResolvedFill,
  type ShapeModel,
  type SlideModel,
} from './deck-model.ts'
import { extractDeckModelFromFile } from './offline-extractor.ts'

// ---------------------------------------------------------------------------
// 1-Based Slide Selection Parser ("1-3,5" or [1, 2, 3])
// ---------------------------------------------------------------------------

export function parseSlideSelection(spec: string | number[] | undefined, totalSlides: number): number[] {
  if (spec === undefined) {
    return Array.from({ length: totalSlides }, (_, i) => i + 1)
  }
  const selected: number[] = []
  const seen = new Set<number>()
  const addSlide = (n: number) => {
    if (!Number.isInteger(n) || n < 1 || n > totalSlides) {
      throw new Error(
        `INVALID_SLIDE_SELECTION: Slide ${n} is out of range (deck has ${totalSlides} slide${totalSlides === 1 ? '' : 's'}, 1-based).`,
      )
    }
    if (!seen.has(n)) {
      seen.add(n)
      selected.push(n)
    }
  }

  if (Array.isArray(spec)) {
    if (spec.length === 0) {
      throw new Error('INVALID_SLIDE_SELECTION: slides array must not be empty')
    }
    for (const n of spec) addSlide(n)
    return selected
  }

  const trimmed = spec.trim()
  if (!trimmed) {
    throw new Error('INVALID_SLIDE_SELECTION: slides range string must not be empty')
  }
  for (const part of trimmed.split(',')) {
    const token = part.trim()
    if (!token) throw new Error(`INVALID_SLIDE_SELECTION: Empty segment in "${spec}"`)
    const rangeMatch = /^(\d+)\s*-\s*(\d+)$/.exec(token)
    if (rangeMatch) {
      const start = Number.parseInt(rangeMatch[1]!, 10)
      const end = Number.parseInt(rangeMatch[2]!, 10)
      if (start > end) {
        throw new Error(`INVALID_SLIDE_SELECTION: Invalid descending range "${token}"`)
      }
      for (let n = start; n <= end; n++) addSlide(n)
    } else if (/^\d+$/.test(token)) {
      addSlide(Number.parseInt(token, 10))
    } else {
      throw new Error(`INVALID_SLIDE_SELECTION: Unrecognized slide token "${token}"`)
    }
  }
  return selected
}

// ---------------------------------------------------------------------------
// Live Office.js Extractor (produces normalized DeckModel IR via BridgeClient)
// ---------------------------------------------------------------------------

const LIVE_READ_DECK_CODE = `
const pres = context.presentation;
const slides = pres.slides;
slides.load('items');
await context.sync();

let slideWidth = 960;
let slideHeight = 540;
try {
  pres.pageSetup?.load?.('slideWidth,slideHeight');
  await context.sync();
  if (typeof pres.pageSetup?.slideWidth === 'number' && pres.pageSetup.slideWidth > 0) {
    slideWidth = pres.pageSetup.slideWidth;
  }
  if (typeof pres.pageSetup?.slideHeight === 'number' && pres.pageSetup.slideHeight > 0) {
    slideHeight = pres.pageSetup.slideHeight;
  }
} catch (_e) {}

const layouts = [];
try {
  const masters = pres.slideMasters;
  if (masters && typeof masters.load === 'function') {
    masters.load('items/id,items/name,items/layouts/items/id,items/layouts/items/name');
    await context.sync();
    let globalIdx = 0;
    for (let m = 0; m < masters.items.length; m++) {
      const master = masters.items[m];
      const masterLayouts = master.layouts?.items || [];
      for (let l = 0; l < masterLayouts.length; l++) {
        layouts.push({
          index: globalIdx++,
          masterIndex: m,
          layoutIndexInMaster: l,
          id: masterLayouts[l].id,
          name: masterLayouts[l].name || ('Layout ' + (l + 1)),
        });
      }
    }
  }
} catch (_e) {}

const outSlides = [];
for (let i = 0; i < slides.items.length; i++) {
  const s = slides.items[i];
  s.load('id');
  if (s.layout && typeof s.layout.load === 'function') s.layout.load('name');
  if (s.background?.fill && typeof s.background.fill.load === 'function') {
    try { s.background.fill.load('foregroundColor,type'); } catch (_e) {}
  }
  s.shapes.load('items/id,items/name,items/type,items/left,items/top,items/width,items/height');
  await context.sync();

  const rawShapes = [];
  for (let j = 0; j < s.shapes.items.length; j++) {
    const sh = s.shapes.items[j];
    let fillColor = null;
    let fillType = 'none';
    try {
      sh.fill?.load?.('foregroundColor,type');
    } catch (_e) {}
    let tf = null;
    try {
      tf = typeof sh.getTextFrameOrNullObject === 'function' ? sh.getTextFrameOrNullObject() : sh.textFrame;
      tf?.load?.('isNullObject');
    } catch (_e) {}
    await context.sync();

    try {
      if (sh.fill?.foregroundColor) {
        fillColor = sh.fill.foregroundColor;
        fillType = 'solid';
      } else if (sh.fill?.type && String(sh.fill.type).toLowerCase() !== 'nofill') {
        fillType = String(sh.fill.type).toLowerCase();
      }
    } catch (_e) {}

    let text = null;
    let font = null;
    if (tf && !tf.isNullObject && tf.textRange) {
      try {
        tf.textRange.load('text');
        tf.textRange.font?.load?.('size,bold,italic,color,name');
        await context.sync();
        text = typeof tf.textRange.text === 'string' ? tf.textRange.text : '';
        font = {
          size: tf.textRange.font?.size,
          bold: tf.textRange.font?.bold,
          italic: tf.textRange.font?.italic,
          color: tf.textRange.font?.color,
          name: tf.textRange.font?.name,
        };
      } catch (_e) {}
    }

    rawShapes.push({
      id: String(sh.id),
      name: String(sh.name || ('Shape ' + (j + 1))),
      type: String(sh.type || 'GeometricShape'),
      left: Number(sh.left || 0),
      top: Number(sh.top || 0),
      width: Number(sh.width || 0),
      height: Number(sh.height || 0),
      zOrder: j,
      fillColor,
      fillType,
      text,
      font,
    });
  }

  let bgColor = null;
  try {
    if (s.background?.fill?.foregroundColor) bgColor = s.background.fill.foregroundColor;
  } catch (_e) {}

  outSlides.push({
    slide: i + 1,
    id: String(s.id || ('slide-' + (i + 1))),
    layoutName: String(s.layout?.name || 'Blank'),
    bgColor,
    notes: typeof s._notes === 'string' ? s._notes : undefined,
    shapes: rawShapes,
  });
}

return { slideWidth, slideHeight, layouts, slides: outSlides };
`

interface RawLiveShape {
  id: string
  name: string
  type: string
  left: number
  top: number
  width: number
  height: number
  zOrder: number
  fillColor?: string | null
  fillType?: string
  text?: string | null
  font?: {
    size?: number
    bold?: boolean
    italic?: boolean
    color?: string
    name?: string
  } | null
}

interface RawLiveDeckPayload {
  slideWidth?: number
  slideHeight?: number
  layouts?: Array<{
    index: number
    masterIndex: number
    layoutIndexInMaster: number
    name: string
  }>
  slides?: Array<{
    slide: number
    id: string
    layoutName?: string
    bgColor?: string | null
    notes?: string
    shapes: RawLiveShape[]
  }>
}

function tryNormalizeHex(raw: string | null | undefined): string | null {
  if (!raw || typeof raw !== 'string') return null
  const cleaned = raw.trim()
  if (/^#?[0-9a-fA-F]{6}$/.test(cleaned)) {
    return normalizeHex(cleaned)
  }
  return null
}

function mapLiveFill(fillType: string | undefined, fillColor: string | null | undefined): ResolvedFill {
  const hex = tryNormalizeHex(fillColor)
  if (hex) {
    return { kind: 'solid', color: { status: 'resolved', hex, alpha: 1 } }
  }
  const t = (fillType ?? 'none').toLowerCase()
  if (t === 'none' || t === 'nofill') return { kind: 'none' }
  if (t.includes('gradient')) return { kind: 'gradient' }
  if (t.includes('picture') || t.includes('image')) return { kind: 'picture' }
  if (t.includes('pattern')) return { kind: 'pattern' }
  return { kind: 'inherited' }
}

function mapLiveShapeType(raw: string): ShapeModel['type'] {
  const lower = raw.toLowerCase()
  if (lower.includes('table')) return 'table'
  if (lower.includes('chart')) return 'chart'
  if (lower.includes('image') || lower.includes('picture')) return 'picture'
  if (lower.includes('line')) return 'line'
  if (lower.includes('group')) return 'group'
  if (lower.includes('text')) return 'textbox'
  if (lower.includes('geometric') || lower.includes('rect') || lower.includes('auto')) return 'shape'
  return 'other'
}

export async function readLiveDeckModel(
  bridge: BridgeClient,
  presentationId?: string,
): Promise<{ deck: DeckModel; presentationId: string; revision: number }> {
  const res = await bridge.sendCommand('executeCode', { code: LIVE_READ_DECK_CODE }, presentationId)
  const payload = (res.data ?? {}) as RawLiveDeckPayload
  const slideWidth = typeof payload.slideWidth === 'number' && payload.slideWidth > 0 ? payload.slideWidth : 960
  const slideHeight = typeof payload.slideHeight === 'number' && payload.slideHeight > 0 ? payload.slideHeight : 540
  const revisionStr = `live-r${res.revision}`

  const layouts: LayoutModel[] = (payload.layouts ?? []).map((l) => ({
    index: l.index,
    masterIndex: l.masterIndex,
    layoutIndexInMaster: l.layoutIndexInMaster,
    name: l.name,
    placeholders: [],
  }))

  const slides: SlideModel[] = (payload.slides ?? []).map((s, idx) => {
    const bgHex = tryNormalizeHex(s.bgColor)
    const background: ResolvedFill = bgHex
      ? { kind: 'solid', color: { status: 'resolved', hex: bgHex, alpha: 1 } }
      : { kind: 'solid', color: { status: 'resolved', hex: '#FFFFFF', alpha: 1 } }

    const shapes: ShapeModel[] = (s.shapes ?? []).map((sh, sIdx) => {
      const fontColorHex = tryNormalizeHex(sh.font?.color)
      const textModel =
        typeof sh.text === 'string'
          ? {
              fullText: sh.text,
              paragraphs: sh.text.split('\n').map((line) => ({
                text: line,
                level: 0,
                runs: [
                  {
                    text: line,
                    ...(typeof sh.font?.size === 'number' ? { fontSizePt: sh.font.size } : {}),
                    ...(typeof sh.font?.name === 'string' && sh.font.name ? { fontFamily: sh.font.name } : {}),
                    ...(typeof sh.font?.bold === 'boolean' ? { bold: sh.font.bold } : {}),
                    ...(typeof sh.font?.italic === 'boolean' ? { italic: sh.font.italic } : {}),
                    color: fontColorHex
                      ? { status: 'resolved' as const, hex: fontColorHex, alpha: 1 }
                      : { status: 'unresolved' as const, reason: 'Live host did not return hex font color' },
                  },
                ],
              })),
            }
          : undefined

      return {
        id: sh.id,
        name: sh.name,
        type: mapLiveShapeType(sh.type),
        bounds: {
          left: sh.left,
          top: sh.top,
          width: Math.max(0, sh.width),
          height: Math.max(0, sh.height),
        },
        boundsResolved: true,
        rotationDeg: 0,
        zOrder: typeof sh.zOrder === 'number' ? sh.zOrder : sIdx,
        fill: mapLiveFill(sh.fillType, sh.fillColor),
        ...(textModel ? { text: textModel } : {}),
      }
    })

    const contentHash = createHash('sha256')
      .update(JSON.stringify({ revision: revisionStr, slideWidth, slideHeight, background, shapes, notes: s.notes }))
      .digest('hex')

    return {
      slide: idx + 1,
      id: s.id,
      layout: s.layoutName ?? 'Blank',
      masterIndex: 0,
      hidden: false,
      background,
      shapes,
      ...(s.notes ? { notes: s.notes } : {}),
      contentHash,
    }
  })

  const presentations = await bridge.listPresentations().catch(() => [])
  const match = presentations.find((p) => p.presentationId === res.presentationId)

  const deck = DeckModelSchema.parse({
    source: 'live',
    ...(match?.filePath ? { filePath: match.filePath } : {}),
    revision: revisionStr,
    slideWidth,
    slideHeight,
    themes: [{ ...DEFAULT_THEME }],
    theme: { ...DEFAULT_THEME },
    layouts,
    slides,
  })

  return {
    deck,
    presentationId: res.presentationId,
    revision: res.revision,
  }
}

export async function captureLiveSlidePngBase64(
  bridge: BridgeClient,
  presentationId: string,
  slideNumber: number,
  width: number,
): Promise<string> {
  if (!Number.isInteger(slideNumber) || slideNumber < 1) {
    throw new Error(`INVALID_SLIDE_NUMBER: Expected positive integer slideNumber, got ${slideNumber}`)
  }
  const safeWidth = Math.min(3840, Math.max(160, Math.round(width)))
  const code = `
const slides = context.presentation.slides;
slides.load('items');
await context.sync();
const target = slides.items[${slideNumber - 1}];
if (!target) throw new Error('Slide ${slideNumber} not found');
if (typeof target.getImageAsBase64 !== 'function') {
  throw new Error('PowerPointApi 1.8 slide.getImageAsBase64 is not supported on this host');
}
const img = target.getImageAsBase64({ width: ${safeWidth} });
await context.sync();
return img.value;
`
  const res = await bridge.sendCommand('executeCode', { code }, presentationId)
  if (typeof res.data !== 'string' || res.data.length === 0) {
    throw new Error(`EMPTY_LIVE_CAPTURE: Live PowerPoint returned empty image for slide ${slideNumber}`)
  }
  return res.data
}

// ---------------------------------------------------------------------------
// Unified Target Loader (Live PowerPoint OR local .pptx file)
// ---------------------------------------------------------------------------

export interface DeckTargetInput {
  presentationId?: string
  filePath?: string
}

export interface LoadedDeckContext {
  source: 'live' | 'file'
  deckKey: string
  deck: DeckModel
  presentationId?: string
  liveRevisionNumber?: number
  filePath?: string
}

export async function loadDeckFromTarget(bridge: BridgeClient, target?: DeckTargetInput): Promise<LoadedDeckContext> {
  if (target?.filePath) {
    const resolved = resolve(target.filePath)
    const canonPath = existsSync(resolved) ? realpathSync(resolved) : resolved
    const deck = await extractDeckModelFromFile(canonPath)
    return {
      source: 'file',
      deckKey: `file:${canonPath}`,
      deck,
      filePath: canonPath,
    }
  }
  const live = await readLiveDeckModel(bridge, target?.presentationId)
  return {
    source: 'live',
    deckKey: `live:${live.presentationId}`,
    deck: live.deck,
    presentationId: live.presentationId,
    liveRevisionNumber: live.revision,
  }
}
