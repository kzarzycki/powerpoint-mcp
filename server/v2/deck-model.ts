import type { Element } from '@xmldom/xmldom'
import { z } from 'zod'

// ---------------------------------------------------------------------------
// Core schemas
// ---------------------------------------------------------------------------

export const HexColorSchema = z.string().regex(/^#[0-9A-Fa-f]{6}$/, 'Expected #RRGGBB hex color')

export const ResolvedColorSchema = z.discriminatedUnion('status', [
  z.object({
    status: z.literal('resolved'),
    hex: HexColorSchema,
    alpha: z.number().min(0).max(1).optional(),
  }),
  z.object({
    status: z.literal('unresolved'),
    reason: z.string(),
  }),
])
export type ResolvedColor = z.infer<typeof ResolvedColorSchema>

export const ResolvedFillSchema = z.discriminatedUnion('kind', [
  z.object({ kind: z.literal('solid'), color: ResolvedColorSchema }),
  z.object({ kind: z.literal('none') }),
  z.object({ kind: z.literal('gradient'), resolvedColor: ResolvedColorSchema.optional() }),
  z.object({ kind: z.literal('picture') }),
  z.object({ kind: z.literal('pattern'), resolvedColor: ResolvedColorSchema.optional() }),
  z.object({ kind: z.literal('inherited'), resolvedColor: ResolvedColorSchema.optional() }),
  z.object({ kind: z.literal('unknown'), reason: z.string().optional() }),
])
export type ResolvedFill = z.infer<typeof ResolvedFillSchema>

export const BoundsSchema = z.object({
  left: z.number(),
  top: z.number(),
  width: z.number().nonnegative(),
  height: z.number().nonnegative(),
})
export type Bounds = z.infer<typeof BoundsSchema>

export const TextRunModelSchema = z.object({
  text: z.string(),
  fontFamily: z.string().optional(),
  fontSizePt: z.number().positive().optional(),
  bold: z.boolean().optional(),
  italic: z.boolean().optional(),
  color: ResolvedColorSchema.optional(),
})
export type TextRunModel = z.infer<typeof TextRunModelSchema>

export const ParagraphModelSchema = z.object({
  text: z.string(),
  level: z.number().int().min(0).default(0),
  alignment: z.string().optional(),
  runs: z.array(TextRunModelSchema),
})
export type ParagraphModel = z.infer<typeof ParagraphModelSchema>

export const TextModelSchema = z.object({
  fullText: z.string(),
  paragraphs: z.array(ParagraphModelSchema),
  marginsPt: z
    .object({
      left: z.number(),
      right: z.number(),
      top: z.number(),
      bottom: z.number(),
    })
    .optional(),
  wrap: z.boolean().optional(),
  autoFit: z.enum(['none', 'normal', 'shape', 'unknown']).optional(),
})
export type TextModel = z.infer<typeof TextModelSchema>

export const TableSummarySchema = z.object({
  rows: z.number().int().min(0),
  cols: z.number().int().min(0),
  cells: z.array(z.array(z.string())).optional(),
})
export type TableSummary = z.infer<typeof TableSummarySchema>

export const ChartSeriesModelSchema = z.object({
  name: z.string(),
  values: z.array(z.number().nullable()),
  categories: z.array(z.string().nullable()).optional(),
  xValues: z.array(z.number().nullable()).optional(),
  declaredPointCount: z.number().int().min(0).optional(),
  hasSparseHoles: z.boolean().optional(),
})

export const ChartSummarySchema = z.object({
  chartType: z.string(),
  title: z.string().optional(),
  categories: z.array(z.string()),
  series: z.array(ChartSeriesModelSchema),
  supported: z.boolean().default(true),
  unsupportedReason: z.string().optional(),
  parseError: z.string().optional(),
})
export type ChartSummary = z.infer<typeof ChartSummarySchema>

export const ShapeModelSchema = z.object({
  id: z.string(),
  name: z.string(),
  type: z.enum(['shape', 'textbox', 'placeholder', 'picture', 'table', 'chart', 'line', 'group', 'other']),
  placeholder: z
    .object({
      type: z.string(),
      idx: z.number().int().min(0),
    })
    .optional(),
  bounds: BoundsSchema,
  boundsResolved: z.boolean().default(true),
  rotationDeg: z.number().default(0),
  rotationResolved: z.boolean().optional(),
  zOrder: z.number().int().min(0),
  groupId: z.string().optional(),
  fill: ResolvedFillSchema,
  line: z
    .object({
      widthPt: z.number().optional(),
      color: ResolvedColorSchema.optional(),
    })
    .optional(),
  text: TextModelSchema.optional(),
  table: TableSummarySchema.optional(),
  chart: ChartSummarySchema.optional(),
})
export type ShapeModel = z.infer<typeof ShapeModelSchema>

export const ResolvedThemeSchema = z.object({
  name: z.string(),
  masterIndex: z.number().int().min(0).default(0),
  colors: z.record(z.string(), HexColorSchema),
  colorMap: z.record(z.string(), z.string()).default({}),
  fonts: z.object({
    major: z.string(),
    minor: z.string(),
  }),
})
export type ResolvedTheme = z.infer<typeof ResolvedThemeSchema>

export const LayoutPlaceholderModelSchema = z.object({
  type: z.string(),
  idx: z.number().int().min(0),
  name: z.string().optional(),
  description: z.string().optional(),
  bounds: BoundsSchema.optional(),
})

export const LayoutModelSchema = z.object({
  index: z.number().int().min(0),
  masterIndex: z.number().int().min(0),
  layoutIndexInMaster: z.number().int().min(0),
  partPath: z.string().optional(),
  name: z.string(),
  type: z.string().optional(),
  placeholders: z.array(LayoutPlaceholderModelSchema),
  usedBySlides: z.array(z.number().int().min(1)).optional(),
})
export type LayoutModel = z.infer<typeof LayoutModelSchema>

export const SlideModelSchema = z.object({
  slide: z.number().int().min(1),
  id: z.string(),
  layout: z.string(),
  layoutType: z.string().optional(),
  layoutPartPath: z.string().optional(),
  layoutIndexInMaster: z.number().int().min(0).optional(),
  masterIndex: z.number().int().min(0).default(0),
  masterIndexResolved: z.boolean().optional(),
  hidden: z.boolean().default(false),
  hiddenResolved: z.boolean().optional(),
  background: ResolvedFillSchema,
  shapes: z.array(ShapeModelSchema),
  notes: z.string().optional(),
  notesResolved: z.boolean().optional(),
  contentHash: z.string().optional(),
})
export type SlideModel = z.infer<typeof SlideModelSchema>

export const DeckModelSchema = z.object({
  source: z.enum(['live', 'file']),
  filePath: z.string().optional(),
  revision: z.string(),
  slideWidth: z.number().positive(),
  slideHeight: z.number().positive(),
  canvasDimensionsResolved: z.boolean().optional(),
  themes: z.array(ResolvedThemeSchema),
  theme: ResolvedThemeSchema,
  themeResolved: z.boolean().optional(),
  placeholdersResolved: z.boolean().optional(),
  layouts: z.array(LayoutModelSchema),
  slides: z.array(SlideModelSchema),
})
export type DeckModel = z.infer<typeof DeckModelSchema>

// ---------------------------------------------------------------------------
// Default Office color map (standard ECMA-376 <p:clrMap>)
// ---------------------------------------------------------------------------

export const DEFAULT_COLOR_MAP: Record<string, string> = {
  bg1: 'lt1',
  tx1: 'dk1',
  bg2: 'lt2',
  tx2: 'dk2',
  accent1: 'accent1',
  accent2: 'accent2',
  accent3: 'accent3',
  accent4: 'accent4',
  accent5: 'accent5',
  accent6: 'accent6',
  hlink: 'hlink',
  folHlink: 'folHlink',
}

export const DEFAULT_THEME: ResolvedTheme = {
  name: 'Office Default',
  masterIndex: 0,
  colors: {
    dk1: '#000000',
    lt1: '#FFFFFF',
    dk2: '#44546A',
    lt2: '#E7E6E6',
    accent1: '#4472C4',
    accent2: '#ED7D31',
    accent3: '#A5A5A5',
    accent4: '#FFC000',
    accent5: '#5B9BD5',
    accent6: '#70AD47',
    hlink: '#0563C1',
    folHlink: '#954F72',
  },
  colorMap: { ...DEFAULT_COLOR_MAP },
  fonts: { major: 'Calibri Light', minor: 'Calibri' },
}

// ---------------------------------------------------------------------------
// Pure color math (ECMA-376 DrawingML transforms + WCAG 2.1 contrast)
// ---------------------------------------------------------------------------

export function normalizeHex(raw: string): string | null {
  const cleaned = raw.trim().replace(/^#/, '')
  if (/^[0-9A-Fa-f]{6}$/.test(cleaned)) {
    return `#${cleaned.toUpperCase()}`
  }
  if (/^[0-9A-Fa-f]{3}$/.test(cleaned)) {
    const expanded = cleaned
      .split('')
      .map((c) => c + c)
      .join('')
    return `#${expanded.toUpperCase()}`
  }
  return null
}

function hexToRgb(hex: string): [number, number, number] {
  const n = Number.parseInt(hex.slice(1), 16)
  return [(n >> 16) & 0xff, (n >> 8) & 0xff, n & 0xff]
}

function rgbToHex(r: number, g: number, b: number): string {
  const clamp = (v: number) => Math.max(0, Math.min(255, Math.round(v)))
  return `#${[clamp(r), clamp(g), clamp(b)].map((c) => c.toString(16).padStart(2, '0')).join('')}`.toUpperCase()
}

function rgbToHsl(r: number, g: number, b: number): [number, number, number] {
  const rn = r / 255
  const gn = g / 255
  const bn = b / 255
  const max = Math.max(rn, gn, bn)
  const min = Math.min(rn, gn, bn)
  const l = (max + min) / 2
  if (max === min) return [0, 0, l]
  const d = max - min
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min)
  let h = 0
  if (max === rn) h = (gn - bn) / d + (gn < bn ? 6 : 0)
  else if (max === gn) h = (bn - rn) / d + 2
  else h = (rn - gn) / d + 4
  return [h / 6, s, l]
}

function hslToRgb(h: number, s: number, l: number): [number, number, number] {
  if (s === 0) {
    const v = l * 255
    return [v, v, v]
  }
  const hue2rgb = (p: number, q: number, tInput: number): number => {
    let t = tInput
    if (t < 0) t += 1
    if (t > 1) t -= 1
    if (t < 1 / 6) return p + (q - p) * 6 * t
    if (t < 1 / 2) return q
    if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6
    return p
  }
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s
  const p = 2 * l - q
  return [hue2rgb(p, q, h + 1 / 3) * 255, hue2rgb(p, q, h) * 255, hue2rgb(p, q, h - 1 / 3) * 255]
}

export interface DrawingMlColorTransforms {
  /** 0..100000 (DrawingML percentage * 1000) */
  tint?: number
  shade?: number
  lumMod?: number
  lumOff?: number
  alpha?: number
}

export type DrawingMlColorTransformOp = {
  kind: 'tint' | 'shade' | 'lumMod' | 'lumOff' | 'alpha'
  /** 0..100000 (DrawingML percentage * 1000) */
  val: number
}

function normalizeTransformOps(
  tx: DrawingMlColorTransforms | DrawingMlColorTransformOp[],
): DrawingMlColorTransformOp[] {
  if (Array.isArray(tx)) return tx
  const ops: DrawingMlColorTransformOp[] = []
  if (tx.tint !== undefined) ops.push({ kind: 'tint', val: tx.tint })
  if (tx.shade !== undefined) ops.push({ kind: 'shade', val: tx.shade })
  if (tx.lumMod !== undefined) ops.push({ kind: 'lumMod', val: tx.lumMod })
  if (tx.lumOff !== undefined) ops.push({ kind: 'lumOff', val: tx.lumOff })
  if (tx.alpha !== undefined) ops.push({ kind: 'alpha', val: tx.alpha })
  return ops
}

/**
 * Apply ECMA-376 DrawingML color transforms in exact document order to a #RRGGBB hex color.
 */
export function applyDrawingMlTransforms(
  hex: string,
  tx: DrawingMlColorTransforms | DrawingMlColorTransformOp[],
): { hex: string; alpha?: number } {
  let [r, g, b] = hexToRgb(hex)
  let alpha: number | undefined

  for (const op of normalizeTransformOps(tx)) {
    const f = op.val / 100_000
    if (op.kind === 'tint') {
      // ECMA-376 §20.1.2.3.34: c' = c * f + 255 * (1 - f)
      r = r * f + 255 * (1 - f)
      g = g * f + 255 * (1 - f)
      b = b * f + 255 * (1 - f)
    } else if (op.kind === 'shade') {
      // ECMA-376 §20.1.2.3.31: c' = c * f
      r *= f
      g *= f
      b *= f
    } else if (op.kind === 'lumMod') {
      const [h, s, l] = rgbToHsl(r, g, b)
      ;[r, g, b] = hslToRgb(h, s, Math.max(0, Math.min(1, l * f)))
    } else if (op.kind === 'lumOff') {
      const [h, s, l] = rgbToHsl(r, g, b)
      ;[r, g, b] = hslToRgb(h, s, Math.max(0, Math.min(1, l + f)))
    } else if (op.kind === 'alpha') {
      alpha = Math.max(0, Math.min(1, f))
    }
  }

  return { hex: rgbToHex(r, g, b), ...(alpha !== undefined ? { alpha } : {}) }
}

const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'

function readColorTransforms(colorEl: Element): DrawingMlColorTransformOp[] {
  const ops: DrawingMlColorTransformOp[] = []
  for (let i = 0; i < colorEl.childNodes.length; i++) {
    const child = colorEl.childNodes[i] as Element
    if (child.nodeType !== 1) continue
    const valStr = child.getAttribute('val')
    if (!valStr) continue
    const val = Number.parseInt(valStr, 10)
    if (Number.isNaN(val)) continue
    if (
      child.localName === 'tint' ||
      child.localName === 'shade' ||
      child.localName === 'lumMod' ||
      child.localName === 'lumOff' ||
      child.localName === 'alpha'
    ) {
      ops.push({ kind: child.localName, val })
    }
  }
  return ops
}

/**
 * Resolve any DrawingML color container (e.g. <a:solidFill>, <a:srgbClr>, <a:schemeClr>, <a:sysClr>)
 * against a master theme + colorMap, with optional placeholder color (`phClr`) substitution.
 */
export function resolveColorElement(
  container: Element,
  theme: ResolvedTheme,
  placeholderColorHex?: string,
): ResolvedColor {
  const srgb = container.localName === 'srgbClr' ? container : container.getElementsByTagNameNS(NS_A, 'srgbClr')[0]
  if (srgb) {
    const hex = normalizeHex(srgb.getAttribute('val') ?? '')
    if (!hex) return { status: 'unresolved', reason: 'Invalid srgbClr value' }
    const out = applyDrawingMlTransforms(hex, readColorTransforms(srgb))
    return { status: 'resolved', hex: out.hex, ...(out.alpha !== undefined ? { alpha: out.alpha } : {}) }
  }

  const sys = container.localName === 'sysClr' ? container : container.getElementsByTagNameNS(NS_A, 'sysClr')[0]
  if (sys) {
    // ECMA-376: sysClr carries symbolic `val` (e.g. "windowText") and concrete cached hex `lastClr`
    const hex = normalizeHex(sys.getAttribute('lastClr') ?? '') ?? normalizeHex(sys.getAttribute('val') ?? '')
    if (!hex) {
      const sym = sys.getAttribute('val') ?? 'unknown'
      if (sym === 'windowText') return { status: 'resolved', hex: '#000000' }
      if (sym === 'window') return { status: 'resolved', hex: '#FFFFFF' }
      return { status: 'unresolved', reason: `System color "${sym}" has no lastClr` }
    }
    const out = applyDrawingMlTransforms(hex, readColorTransforms(sys))
    return { status: 'resolved', hex: out.hex, ...(out.alpha !== undefined ? { alpha: out.alpha } : {}) }
  }

  const scheme =
    container.localName === 'schemeClr' ? container : container.getElementsByTagNameNS(NS_A, 'schemeClr')[0]
  if (scheme) {
    const key = scheme.getAttribute('val') ?? ''
    if (key === 'phClr') {
      if (!placeholderColorHex) {
        return { status: 'unresolved', reason: 'Placeholder color phClr has no bound color' }
      }
      const out = applyDrawingMlTransforms(placeholderColorHex, readColorTransforms(scheme))
      return { status: 'resolved', hex: out.hex, ...(out.alpha !== undefined ? { alpha: out.alpha } : {}) }
    }
    const mapped = theme.colorMap[key] ?? DEFAULT_COLOR_MAP[key] ?? key
    const baseHex = theme.colors[mapped] ?? theme.colors[key]
    if (!baseHex) return { status: 'unresolved', reason: `Theme scheme color "${key}" not found` }
    const out = applyDrawingMlTransforms(baseHex, readColorTransforms(scheme))
    return { status: 'resolved', hex: out.hex, ...(out.alpha !== undefined ? { alpha: out.alpha } : {}) }
  }

  return { status: 'unresolved', reason: 'Unsupported color element' }
}

/** Alpha-composite a foreground #RRGGBB with alpha in [0,1] over an opaque #RRGGBB background. */
export function alphaCompositeHex(fgHex: string, fgAlpha: number, bgHex: string): string {
  const a = Math.max(0, Math.min(1, fgAlpha))
  const [fr, fg, fb] = hexToRgb(fgHex)
  const [br, bg, bb] = hexToRgb(bgHex)
  return rgbToHex(fr * a + br * (1 - a), fg * a + bg * (1 - a), fb * a + bb * (1 - a))
}

function relativeLuminance(hex: string): number {
  const [r, g, b] = hexToRgb(hex).map((c) => {
    const s = c / 255
    return s <= 0.03928 ? s / 12.92 : ((s + 0.055) / 1.055) ** 2.4
  }) as [number, number, number]
  return 0.2126 * r + 0.7152 * g + 0.0722 * b
}

/** Full-precision WCAG 2.1 contrast ratio between two #RRGGBB colors (range 1..21). */
export function wcagContrastRatio(hexA: string, hexB: string): number {
  const l1 = relativeLuminance(hexA)
  const l2 = relativeLuminance(hexB)
  const lighter = Math.max(l1, l2)
  const darker = Math.min(l1, l2)
  return (lighter + 0.05) / (darker + 0.05)
}

/** Euclidean RGB distance between two #RRGGBB hex colors (0..441.67). */
export function colorDistanceRgb(hexA: string, hexB: string): number {
  const [r1, g1, b1] = hexToRgb(hexA)
  const [r2, g2, b2] = hexToRgb(hexB)
  return Math.sqrt((r1 - r2) ** 2 + (g1 - g2) ** 2 + (b1 - b2) ** 2)
}
