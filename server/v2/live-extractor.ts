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
import { extractDeckModelFromBuffer, extractDeckModelFromFile } from './offline-extractor.ts'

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
// Live Office.js Extractor (Hybrid OOXML + Office.js -> normalized DeckModel)
// ---------------------------------------------------------------------------

export const LIVE_CANVAS_DIMENSIONS_CODE = `
const pres = context.presentation;
let slideWidth = null;
let slideHeight = null;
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
return { slideWidth, slideHeight };
`

export const LIVE_EXPORT_OOXML_CODE = `
if (typeof Office === 'undefined' || !Office?.context?.document || typeof Office.context.document.getFileAsync !== 'function') {
  return { supported: false, reason: 'Office.context.document.getFileAsync is not available on this host' };
}
return new Promise(function(resolve, reject) {
  Office.context.document.getFileAsync(Office.FileType.Compressed, { sliceSize: 4194304 }, function(result) {
    if (result.status !== Office.AsyncResultStatus.Succeeded) {
      reject(new Error(result.error?.message || 'getFileAsync failed'));
      return;
    }
    var file = result.value;
    var sliceCount = file.sliceCount;
    var sliceData = [];
    var totalSize = 0;
    function getNextSlice(index) {
      if (index >= sliceCount) {
        file.closeAsync();
        var combined = new Uint8Array(totalSize);
        var offset = 0;
        for (var i = 0; i < sliceData.length; i++) {
          var arr = new Uint8Array(sliceData[i]);
          combined.set(arr, offset);
          offset += arr.length;
        }
        var binary = '';
        var chunk = 8192;
        for (var j = 0; j < combined.length; j += chunk) {
          binary += String.fromCharCode.apply(null, combined.subarray(j, Math.min(j + chunk, combined.length)));
        }
        resolve({ supported: true, base64: btoa(binary) });
        return;
      }
      file.getSliceAsync(index, function(sliceResult) {
        if (sliceResult.status !== Office.AsyncResultStatus.Succeeded) {
          file.closeAsync();
          reject(new Error(sliceResult.error?.message || 'getSliceAsync failed'));
          return;
        }
        sliceData.push(sliceResult.value.data);
        totalSize += sliceResult.value.data.length;
        getNextSlice(index + 1);
      });
    }
    getNextSlice(0);
  });
});
`

export const LIVE_READ_DECK_CODE = `
const pres = context.presentation;
const slides = pres.slides;
slides.load('items');
await context.sync();

let slideWidth = null;
let slideHeight = null;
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
  s.shapes.load('items/id,items/name,items/type,items/left,items/top,items/width,items/height,items/rotation');
  await context.sync();

  const rawShapes = [];
  for (let j = 0; j < s.shapes.items.length; j++) {
    const sh = s.shapes.items[j];
    let fillColor = null;
    let fillType = 'unknown';
    try {
      sh.fill?.load?.('foregroundColor,type');
    } catch (_e) {}
    let tf = null;
    try {
      tf = typeof sh.getTextFrameOrNullObject === 'function' ? sh.getTextFrameOrNullObject() : sh.textFrame;
      tf?.load?.('isNullObject');
    } catch (_e) {}
    let phType = null;
    await context.sync();

    // placeholderFormat fails the whole batch for a shape that is not a placeholder (GeneralException on
    // PowerPoint for Mac), so load it only for placeholders and in its own guarded sync.
    if (String(sh.type) === 'Placeholder' && sh.placeholderFormat && typeof sh.placeholderFormat.load === 'function') {
      try {
        sh.placeholderFormat.load('type');
        await context.sync();
        if (typeof sh.placeholderFormat.type === 'string' && sh.placeholderFormat.type) {
          phType = sh.placeholderFormat.type;
        }
      } catch (_e) {}
    }

    try {
      if (sh.fill?.foregroundColor) {
        fillColor = sh.fill.foregroundColor;
        fillType = 'solid';
      } else if (sh.fill?.type) {
        fillType = String(sh.fill.type).toLowerCase();
      } else {
        fillType = 'none';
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

    let tableCells = null;
    if (String(sh.type || '').toLowerCase().includes('table') && sh.table) {
      try {
        sh.table.load('rowCount,columnCount,values');
        await context.sync();
        if (Array.isArray(sh.table.values)) {
          tableCells = {
            rows: Number(sh.table.rowCount || sh.table.values.length),
            cols: Number(sh.table.columnCount || (sh.table.values[0]?.length || 0)),
            cells: sh.table.values,
          };
        }
      } catch (_e) {}
    }

    rawShapes.push({
      id: String(sh.id),
      name: String(sh.name || ('Shape ' + (j + 1))),
      type: String(sh.type || 'GeometricShape'),
      left: typeof sh.left === 'number' && Number.isFinite(sh.left) ? sh.left : null,
      top: typeof sh.top === 'number' && Number.isFinite(sh.top) ? sh.top : null,
      width: typeof sh.width === 'number' && Number.isFinite(sh.width) ? sh.width : null,
      height: typeof sh.height === 'number' && Number.isFinite(sh.height) ? sh.height : null,
      rotation: typeof sh.rotation === 'number' && Number.isFinite(sh.rotation) ? sh.rotation : null,
      placeholderType: phType,
      zOrder: j,
      fillColor,
      fillType,
      text,
      font,
      table: tableCells,
    });
  }

  let bgColor = null;
  let bgFillType = null;
  try {
    if (s.background?.fill?.foregroundColor) {
      bgColor = s.background.fill.foregroundColor;
      bgFillType = 'solid';
    } else if (s.background?.fill?.type) {
      bgFillType = String(s.background.fill.type).toLowerCase();
    }
  } catch (_e) {}

  outSlides.push({
    slide: i + 1,
    id: String(s.id || ('slide-' + (i + 1))),
    layoutName: String(s.layout?.name || 'Blank'),
    bgColor,
    bgFillType,
    shapes: rawShapes,
  });
}

let ooxmlBase64 = null;
let ooxmlConsistent = false;
if (typeof Office !== 'undefined' && Office?.context?.document && typeof Office.context.document.getFileAsync === 'function') {
  try {
    ooxmlBase64 = await new Promise(function(resolveOoxml, rejectOoxml) {
      Office.context.document.getFileAsync(Office.FileType.Compressed, { sliceSize: 4194304 }, function(result) {
        if (result.status !== Office.AsyncResultStatus.Succeeded) {
          rejectOoxml(new Error(result.error?.message || 'getFileAsync failed'));
          return;
        }
        var file = result.value;
        var sliceCount = file.sliceCount;
        var sliceData = [];
        var totalSize = 0;
        function nextSlice(idx) {
          if (idx >= sliceCount) {
            file.closeAsync();
            var combined = new Uint8Array(totalSize);
            var offset = 0;
            for (var k = 0; k < sliceData.length; k++) {
              var arr = new Uint8Array(sliceData[k]);
              combined.set(arr, offset);
              offset += arr.length;
            }
            var binary = '';
            var chunk = 8192;
            for (var j = 0; j < combined.length; j += chunk) {
              binary += String.fromCharCode.apply(null, combined.subarray(j, Math.min(j + chunk, combined.length)));
            }
            resolveOoxml(btoa(binary));
            return;
          }
          file.getSliceAsync(idx, function(sr) {
            if (sr.status !== Office.AsyncResultStatus.Succeeded) {
              file.closeAsync();
              rejectOoxml(new Error(sr.error?.message || 'getSliceAsync failed'));
              return;
            }
            sliceData.push(sr.value.data);
            totalSize += sr.value.data.length;
            nextSlice(idx + 1);
          });
        }
        nextSlice(0);
      });
    });
    // Verify slide list & ordering did not mutate while getFileAsync streamed slices
    const verifySlides = pres.slides;
    verifySlides.load('items');
    await context.sync();
    ooxmlConsistent =
      verifySlides.items.length === outSlides.length &&
      verifySlides.items.every((sl, idx) => String(sl.id || ('slide-' + (idx + 1))) === outSlides[idx].id);
  } catch (_e) {
    ooxmlBase64 = null;
    ooxmlConsistent = false;
  }
}

return { slideWidth, slideHeight, layouts, slides: outSlides, ooxmlBase64, ooxmlConsistent };
`

interface RawLiveShape {
  id: string
  name: string
  type: string
  left: number | null
  top: number | null
  width: number | null
  height: number | null
  rotation?: number | null
  placeholderType?: string | null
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
  table?: {
    rows: number
    cols: number
    cells: string[][]
  } | null
}

interface RawLiveDeckPayload {
  slideWidth?: number | null
  slideHeight?: number | null
  ooxmlBase64?: string | null
  ooxmlConsistent?: boolean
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
    bgFillType?: string | null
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

function mapLiveFill(fillType: string | undefined | null, fillColor: string | null | undefined): ResolvedFill {
  const hex = tryNormalizeHex(fillColor)
  if (hex) {
    return { kind: 'solid', color: { status: 'resolved', hex, alpha: 1 } }
  }
  const t = (fillType ?? '').toLowerCase()
  if (t === 'none' || t === 'nofill') return { kind: 'none' }
  if (t.includes('gradient')) return { kind: 'gradient' }
  if (t.includes('picture') || t.includes('image')) return { kind: 'picture' }
  if (t.includes('pattern')) return { kind: 'pattern' }
  if (!t || t === 'unknown') {
    return { kind: 'unknown', reason: 'Live Office.js host did not report fill' }
  }
  return { kind: 'inherited' }
}

function mapLiveShapeType(raw: string): ShapeModel['type'] {
  const lower = raw.toLowerCase()
  if (lower.includes('table')) return 'table'
  if (lower.includes('chart')) return 'chart'
  if (lower.includes('image') || lower.includes('picture')) return 'picture'
  if (lower.includes('line')) return 'line'
  if (lower.includes('group')) return 'group'
  if (lower.includes('placeholder')) return 'placeholder'
  if (lower.includes('text')) return 'textbox'
  if (lower.includes('geometric') || lower.includes('rect') || lower.includes('auto')) return 'shape'
  return 'other'
}

/**
 * Attempt to export the current live in-memory presentation OOXML via Common API `getFileAsync`.
 * Returns `null` cleanly when the host does not support `getFileAsync` (never falls back to stale disk files).
 */
export async function exportLiveOoxmlBuffer(
  bridge: BridgeClient,
  presentationId?: string,
): Promise<{ buffer: Buffer; presentationId: string; revision: number } | null> {
  try {
    const res = await bridge.sendCommand('executeCode', { code: LIVE_EXPORT_OOXML_CODE }, presentationId, 60_000)
    const data = res.data as { supported?: boolean; base64?: string } | null
    if (data?.supported && typeof data.base64 === 'string' && data.base64.length > 0) {
      return {
        buffer: Buffer.from(data.base64, 'base64'),
        presentationId: res.presentationId,
        revision: res.revision,
      }
    }
    return null
  } catch {
    return null
  }
}

/**
 * Resolve the actual canvas dimensions (slideWidth, slideHeight in points) of the
 * target live presentation BEFORE compiling compose/SDK layouts (P1-02).
 * Never silently assumes 960x540 when the presentation has different dimensions (e.g. 4:3 720x540).
 */
export async function queryLiveCanvasDimensions(
  bridge: BridgeClient,
  presentationId?: string,
): Promise<{ presentationId: string; slideWidth: number; slideHeight: number; revision: number }> {
  const res = await bridge.sendCommand('executeCode', { code: LIVE_CANVAS_DIMENSIONS_CODE }, presentationId)
  const payload = (res.data ?? {}) as { slideWidth?: number | null; slideHeight?: number | null }
  if (
    typeof payload.slideWidth === 'number' &&
    payload.slideWidth > 0 &&
    typeof payload.slideHeight === 'number' &&
    payload.slideHeight > 0
  ) {
    return {
      presentationId: res.presentationId,
      slideWidth: payload.slideWidth,
      slideHeight: payload.slideHeight,
      revision: res.revision,
    }
  }

  // Fallback: extract real <p:sldSz> from live OOXML if pageSetup wasn't available
  const exported = await exportLiveOoxmlBuffer(bridge, res.presentationId)
  if (exported) {
    const ooxmlDeck = await extractDeckModelFromBuffer(exported.buffer, { source: 'live', strict: true })
    return {
      presentationId: res.presentationId,
      slideWidth: ooxmlDeck.slideWidth,
      slideHeight: ooxmlDeck.slideHeight,
      revision: res.revision,
    }
  }

  throw new Error(
    `CANVAS_DIMENSIONS_UNAVAILABLE: Target presentation "${res.presentationId}" did not report slideWidth/slideHeight via pageSetup or OOXML export.`,
  )
}

export async function readLiveDeckModel(
  bridge: BridgeClient,
  presentationId?: string,
): Promise<{
  deck: DeckModel
  presentationId: string
  revision: number
  extractionMode: 'live-ooxml+officejs' | 'officejs-only'
}> {
  const res = await bridge.sendCommand('executeCode', { code: LIVE_READ_DECK_CODE }, presentationId)
  const payload = (res.data ?? {}) as RawLiveDeckPayload
  const revisionStr = `live-r${res.revision}`

  const presentations = await bridge.listPresentations().catch(() => [])
  const match = presentations.find((p) => p.presentationId === res.presentationId)

  // P1-08 & P1-C: Prefer atomic single-transaction hybrid live OOXML + Office.js extraction
  // captured inside the SAME locked executeCode transaction so slide IDs, order, and revision
  // are guaranteed consistent with the exported OOXML snapshot.
  if (typeof payload.ooxmlBase64 === 'string' && payload.ooxmlBase64.length > 0 && payload.ooxmlConsistent !== false) {
    try {
      const ooxmlDeck = await extractDeckModelFromBuffer(Buffer.from(payload.ooxmlBase64, 'base64'), {
        ...(match?.filePath ? { filePath: match.filePath } : {}),
        source: 'live',
        strict: true,
      })
      const officeSlides = payload.slides ?? []
      if (ooxmlDeck.slides.length === officeSlides.length) {
        const mergedSlides: SlideModel[] = ooxmlDeck.slides.map((s, idx) => ({
          ...s,
          // Preserve live Office.js slide.id so deck_edit / deck_exec slideId targeting matches host
          id: officeSlides[idx]?.id ?? s.id,
          notesResolved: true,
        }))
        const mergedDeck = DeckModelSchema.parse({
          ...ooxmlDeck,
          source: 'live',
          revision: revisionStr,
          slides: mergedSlides,
          canvasDimensionsResolved: true,
          themeResolved: true,
          placeholdersResolved: true,
        })
        return {
          deck: mergedDeck,
          presentationId: res.presentationId,
          revision: res.revision,
          extractionMode: 'live-ooxml+officejs',
        }
      }
    } catch {
      // Fall through to honest Office.js-only extraction below
    }
  }

  // Office.js-only fallback: NEVER fabricate defaults as confirmed facts (P1-07, P1-D, P2-B).
  // Unknown canvas dimensions, backgrounds, themes, rotation, masterIndex, hidden flags,
  // notes, and layout placeholders are explicitly marked unresolved so quality rules never
  // emit confirmed findings from guesses.
  const widthKnown = typeof payload.slideWidth === 'number' && payload.slideWidth > 0
  const heightKnown = typeof payload.slideHeight === 'number' && payload.slideHeight > 0
  const canvasDimensionsResolved = widthKnown && heightKnown
  const slideWidth = widthKnown ? payload.slideWidth! : 960
  const slideHeight = heightKnown ? payload.slideHeight! : 540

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
      : s.bgFillType
        ? mapLiveFill(s.bgFillType, null)
        : { kind: 'unknown', reason: 'Live Office.js host did not report slide background fill' }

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

      const boundsKnown =
        typeof sh.left === 'number' &&
        Number.isFinite(sh.left) &&
        typeof sh.top === 'number' &&
        Number.isFinite(sh.top) &&
        typeof sh.width === 'number' &&
        Number.isFinite(sh.width) &&
        typeof sh.height === 'number' &&
        Number.isFinite(sh.height)
      const rotationKnown = typeof sh.rotation === 'number' && Number.isFinite(sh.rotation)
      return {
        id: sh.id,
        name: sh.name,
        type: mapLiveShapeType(sh.type),
        ...(sh.placeholderType ? { placeholder: { type: sh.placeholderType, idx: 0 } } : {}),
        bounds: boundsKnown
          ? {
              left: sh.left as number,
              top: sh.top as number,
              width: Math.max(0, sh.width as number),
              height: Math.max(0, sh.height as number),
            }
          : { left: 0, top: 0, width: 0, height: 0 },
        boundsResolved: boundsKnown,
        rotationDeg: rotationKnown ? sh.rotation! : 0,
        rotationResolved: rotationKnown,
        zOrder: typeof sh.zOrder === 'number' ? sh.zOrder : sIdx,
        fill: mapLiveFill(sh.fillType, sh.fillColor),
        ...(textModel ? { text: textModel } : {}),
        ...(sh.table ? { table: sh.table } : {}),
      }
    })

    const contentHash = createHash('sha256')
      .update(JSON.stringify({ revision: revisionStr, slideWidth, slideHeight, background, shapes }))
      .digest('hex')

    return {
      slide: idx + 1,
      id: s.id,
      layout: s.layoutName ?? 'Blank',
      masterIndex: 0,
      masterIndexResolved: false,
      hidden: false,
      hiddenResolved: false,
      background,
      shapes,
      notesResolved: false,
      contentHash,
    }
  })

  const deck = DeckModelSchema.parse({
    source: 'live',
    ...(match?.filePath ? { filePath: match.filePath } : {}),
    revision: revisionStr,
    slideWidth,
    slideHeight,
    canvasDimensionsResolved,
    themes: [{ ...DEFAULT_THEME }],
    theme: { ...DEFAULT_THEME },
    themeResolved: false,
    placeholdersResolved: false,
    layouts,
    slides,
  })

  return {
    deck,
    presentationId: res.presentationId,
    revision: res.revision,
    extractionMode: 'officejs-only',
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
  extractionMode?: 'live-ooxml+officejs' | 'officejs-only' | 'file-ooxml'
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
      extractionMode: 'file-ooxml',
    }
  }
  const live = await readLiveDeckModel(bridge, target?.presentationId)
  return {
    source: 'live',
    deckKey: `live:${live.presentationId}`,
    deck: live.deck,
    presentationId: live.presentationId,
    liveRevisionNumber: live.revision,
    extractionMode: live.extractionMode,
  }
}
