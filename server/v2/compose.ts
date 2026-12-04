import { z } from 'zod'
import { HexColorSchema, normalizeHex, wcagContrastRatio } from './deck-model.ts'
import type { SyntheticShapeSpec, SyntheticSlideSpec } from './offline-extractor.ts'
import { type BatchOp, BatchPlanSchema, layoutGrid, layoutSplit } from './sdk.ts'

function requireHex(raw: string): string {
  const hex = normalizeHex(raw)
  if (!hex) throw new Error(`INVALID_HEX: "${raw}"`)
  return hex
}

function escapeXml(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
}

function buildSimpleChartXml(chart: {
  type: 'bar' | 'column' | 'line' | 'pie'
  categories: string[]
  series: Array<{ name: string; values: number[] }>
}): string {
  const plotTag = chart.type === 'line' ? 'c:lineChart' : chart.type === 'pie' ? 'c:pieChart' : 'c:barChart'
  const barDir = chart.type === 'bar' ? '<c:barDir val="bar"/>' : chart.type === 'column' ? '<c:barDir val="col"/>' : ''
  const catPts = chart.categories.map((c, idx) => `<c:pt idx="${idx}"><c:v>${escapeXml(c)}</c:v></c:pt>`).join('')
  const serXml = chart.series
    .map((s, sIdx) => {
      const valPts = s.values.map((v, idx) => `<c:pt idx="${idx}"><c:v>${v}</c:v></c:pt>`).join('')
      return `<c:ser><c:idx val="${sIdx}"/><c:order val="${sIdx}"/><c:tx><c:v>${escapeXml(s.name)}</c:v></c:tx><c:cat><c:strRef><c:strCache><c:ptCount val="${chart.categories.length}"/>${catPts}</c:strCache></c:strRef></c:cat><c:val><c:numRef><c:numCache><c:ptCount val="${s.values.length}"/>${valPts}</c:numCache></c:numRef></c:val></c:ser>`
    })
    .join('')
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
  <c:chart><c:plotArea><${plotTag}>${barDir}${serXml}</${plotTag}></c:plotArea></c:chart>
</c:chartSpace>`
}

// ---------------------------------------------------------------------------
// Declarative Slide Composition Engine + Constraint Kernel
// Supports 8 templates: title, bullets, card-grid, stat-panel, two-column,
// quote, table, chart. Emits validated BatchOp[] (live) + SyntheticSlideSpec
// (offline golden/LibreOffice rendering).
// ---------------------------------------------------------------------------

export const ComposeTemplateSchema = z.enum([
  'title',
  'bullets',
  'card-grid',
  'stat-panel',
  'two-column',
  'quote',
  'table',
  'chart',
])
export type ComposeTemplate = z.infer<typeof ComposeTemplateSchema>

export const ComposeThemeOverrideSchema = z
  .object({
    background: HexColorSchema.transform(requireHex).optional(),
    surface: HexColorSchema.transform(requireHex).optional(),
    border: HexColorSchema.transform(requireHex).optional(),
    text: HexColorSchema.transform(requireHex).optional(),
    muted: HexColorSchema.transform(requireHex).optional(),
    accent: HexColorSchema.transform(requireHex).optional(),
    fontHeading: z.string().min(1).max(80).optional(),
    fontBody: z.string().min(1).max(80).optional(),
  })
  .strict()
export type ComposeThemeOverride = z.infer<typeof ComposeThemeOverrideSchema>

export const ComposeContentSchema = z.object({
  eyebrow: z.string().optional(),
  title: z.string().min(1),
  subtitle: z.string().optional(),
  bullets: z.array(z.string().min(1)).optional(),
  cards: z
    .array(
      z.object({
        title: z.string().min(1),
        body: z.string().min(1),
      }),
    )
    .optional(),
  stats: z
    .array(
      z.object({
        value: z.string().min(1),
        label: z.string().min(1),
        detail: z.string().optional(),
      }),
    )
    .optional(),
  leftColumn: z
    .object({
      heading: z.string().min(1),
      bullets: z.array(z.string().min(1)).min(1),
    })
    .optional(),
  rightColumn: z
    .object({
      heading: z.string().min(1),
      bullets: z.array(z.string().min(1)).min(1),
    })
    .optional(),
  quote: z.string().optional(),
  attribution: z.string().optional(),
  headers: z.array(z.string().min(1)).optional(),
  rows: z.array(z.array(z.string())).optional(),
  chart: z
    .object({
      type: z.enum(['bar', 'column', 'line', 'pie']).default('column'),
      categories: z.array(z.string().min(1)).min(1),
      series: z
        .array(
          z.object({
            name: z.string().min(1),
            values: z.array(z.number().finite()).min(1),
          }),
        )
        .min(1),
    })
    .optional(),
  notes: z.string().optional(),
})
export type ComposeContent = z.infer<typeof ComposeContentSchema>

export const ComposeSlideInputSchema = z.object({
  template: ComposeTemplateSchema,
  slide: z.number().int().min(1).optional(),
  layoutId: z.string().min(1).optional(),
  content: ComposeContentSchema,
  themeOverride: ComposeThemeOverrideSchema.optional(),
  slideWidth: z.number().positive().default(960),
  slideHeight: z.number().positive().default(540),
  minMarginPt: z.number().min(36).max(120).default(48),
  minFontSizePt: z.number().min(12).max(28).default(14),
})
export type ComposeSlideInput = z.input<typeof ComposeSlideInputSchema>

export interface ComposedSlideResult {
  template: ComposeTemplate
  ops: BatchOp[]
  syntheticSlide: SyntheticSlideSpec
  constraintsApplied: string[]
}

interface ResolvedComposePalette {
  background: string
  surface: string
  border: string
  text: string
  muted: string
  accent: string
  fontHeading?: string
  fontBody?: string
}

/**
 * Constraint kernel: guarantees WCAG 2.1 compliant foreground color against a given surface.
 */
function ensureAccessibleColor(
  preferredHex: string,
  bgHex: string,
  minRatio: number,
  constraintsApplied: string[],
  label: string,
): string {
  if (wcagContrastRatio(preferredHex, bgHex) >= minRatio) {
    return preferredHex
  }
  const darkCandidate = '#000000'
  const lightCandidate = '#FFFFFF'
  const best =
    wcagContrastRatio(darkCandidate, bgHex) >= wcagContrastRatio(lightCandidate, bgHex) ? darkCandidate : lightCandidate
  constraintsApplied.push(`contrast_adjusted:${label} (${preferredHex} -> ${best} on ${bgHex})`)
  return best
}

function clampFontSize(requested: number, floor: number, constraintsApplied: string[], label: string): number {
  if (requested >= floor) return requested
  constraintsApplied.push(`font_floor_clamped:${label} (${requested}pt -> ${floor}pt)`)
  return floor
}

function resolvePalette(
  override: ComposeThemeOverride | undefined,
  constraintsApplied: string[],
): ResolvedComposePalette {
  // Align defaults with standard Office DEFAULT_THEME colors so composed slides
  // have zero off-palette warnings AND high WCAG 2.1 contrast out of the box.
  const background = override?.background ?? '#FFFFFF'
  const surface = override?.surface ?? '#E7E6E6'
  const border = override?.border ?? '#44546A'
  const accent = override?.accent ?? '#4472C4'
  const rawText = override?.text ?? '#000000'
  const rawMuted = override?.muted ?? '#44546A'
  const text = ensureAccessibleColor(rawText, background, 4.5, constraintsApplied, 'body_text')
  const muted = ensureAccessibleColor(rawMuted, background, 4.5, constraintsApplied, 'muted_text')
  return {
    background,
    surface,
    border,
    text,
    muted,
    accent,
    ...(override?.fontHeading ? { fontHeading: override.fontHeading } : {}),
    ...(override?.fontBody ? { fontBody: override.fontBody } : {}),
  }
}

/**
 * Compose a slide declaratively with deterministic layout geometry, safe margins,
 * font floor enforcement, and WCAG-verified contrast.
 */
export function composeSlide(input: ComposeSlideInput): ComposedSlideResult {
  const parsed = ComposeSlideInputSchema.parse(input)
  const constraintsApplied: string[] = []
  const palette = resolvePalette(parsed.themeOverride, constraintsApplied)
  const W = parsed.slideWidth
  const H = parsed.slideHeight
  const M = parsed.minMarginPt
  const floor = parsed.minFontSizePt
  const contentW = W - M * 2
  const contentH = H - M * 2

  const ops: BatchOp[] = []
  const synthShapes: SyntheticShapeSpec[] = []
  let synthChart: SyntheticSlideSpec['chart']
  let nextShapeId = 2

  const slideRef: { slide?: number; slideId?: string } =
    parsed.slide !== undefined ? { slide: parsed.slide } : { slideId: '$lastCreated' }

  if (parsed.slide === undefined) {
    ops.push({
      op: 'addSlide',
      ...(parsed.layoutId ? { layoutId: parsed.layoutId } : {}),
    })
  }

  ops.push({ op: 'setBackground', ...slideRef, color: palette.background })

  const clampRect = (r: { left: number; top: number; width: number; height: number }) => {
    const left = Math.max(M, Math.min(r.left, W - M - 16))
    const top = Math.max(M, Math.min(r.top, H - M - 16))
    const width = Math.max(16, Math.min(r.width, W - M - left))
    const height = Math.max(16, Math.min(r.height, H - M - top))
    return {
      left: Math.round(left * 100) / 100,
      top: Math.round(top * 100) / 100,
      width: Math.round(width * 100) / 100,
      height: Math.round(height * 100) / 100,
    }
  }

  const pushText = (spec: {
    name: string
    text: string
    left: number
    top: number
    width: number
    height: number
    fontSize: number
    bold?: boolean
    italic?: boolean
    color?: string
    fontName?: string
    bgHex?: string
  }) => {
    const rect = clampRect(spec)
    const size = clampFontSize(spec.fontSize, floor, constraintsApplied, spec.name)
    const bgHex = spec.bgHex ?? palette.background
    const minRatio = size >= 18 || (size >= 14 && spec.bold) ? 3.0 : 4.5
    const color = ensureAccessibleColor(spec.color ?? palette.text, bgHex, minRatio, constraintsApplied, spec.name)
    const fontName = spec.fontName ?? palette.fontBody
    ops.push({
      op: 'addTextBox',
      ...slideRef,
      name: spec.name,
      text: spec.text,
      ...rect,
      font: {
        size,
        ...(spec.bold !== undefined ? { bold: spec.bold } : {}),
        ...(spec.italic !== undefined ? { italic: spec.italic } : {}),
        color,
        ...(fontName ? { name: fontName } : {}),
      },
    })
    synthShapes.push({
      id: String(nextShapeId++),
      name: spec.name,
      ...rect,
      text: spec.text,
      fontSizePt: size,
      fontColorHex: color,
      ...(fontName ? { fontFamily: fontName } : {}),
      bold: spec.bold,
    })
  }

  const pushCardBox = (spec: {
    name: string
    left: number
    top: number
    width: number
    height: number
    fill?: string
    borderColor?: string
  }) => {
    const rect = clampRect(spec)
    const fillHex = spec.fill ?? palette.surface
    ops.push({
      op: 'addShape',
      ...slideRef,
      geometry: 'RoundRectangle',
      name: spec.name,
      ...rect,
      fill: fillHex,
      lineVisible: true,
      lineColor: spec.borderColor ?? palette.border,
      lineWeight: 1,
    })
    synthShapes.push({
      id: String(nextShapeId++),
      name: spec.name,
      ...rect,
      fillHex,
    })
    return { rect, fillHex }
  }

  const addHeader = (): number => {
    let cursorY = M
    if (parsed.content.eyebrow) {
      pushText({
        name: 'Eyebrow',
        text: parsed.content.eyebrow.toUpperCase(),
        left: M,
        top: cursorY,
        width: contentW,
        height: 28,
        fontSize: Math.max(floor, 14),
        bold: true,
        color: palette.accent,
        fontName: palette.fontHeading,
      })
      cursorY += 32
    }
    pushText({
      name: 'Slide Title',
      text: parsed.content.title,
      left: M,
      top: cursorY,
      width: contentW,
      height: 44,
      fontSize: 28,
      bold: true,
      color: palette.text,
      fontName: palette.fontHeading,
    })
    cursorY += 50
    if (parsed.content.subtitle) {
      pushText({
        name: 'Slide Subtitle',
        text: parsed.content.subtitle,
        left: M,
        top: cursorY,
        width: contentW,
        height: 28,
        fontSize: 16,
        color: palette.muted,
        fontName: palette.fontBody,
      })
      cursorY += 36
    } else {
      cursorY += 12
    }
    return cursorY
  }

  const tpl = parsed.template

  if (tpl === 'title') {
    const accentRect = clampRect({ left: M, top: Math.round(H * 0.3), width: 72, height: 10 })
    ops.push({
      op: 'addShape',
      ...slideRef,
      geometry: 'Rectangle',
      name: 'Accent Bar',
      ...accentRect,
      fill: palette.accent,
      lineVisible: false,
    })
    synthShapes.push({ id: String(nextShapeId++), name: 'Accent Bar', ...accentRect, fillHex: palette.accent })

    pushText({
      name: 'Deck Title',
      text: parsed.content.title,
      left: M,
      top: accentRect.top + 26,
      width: contentW,
      height: 92,
      fontSize: 40,
      bold: true,
      color: palette.text,
      fontName: palette.fontHeading,
    })
    if (parsed.content.subtitle) {
      pushText({
        name: 'Deck Subtitle',
        text: parsed.content.subtitle,
        left: M,
        top: accentRect.top + 132,
        width: Math.round(contentW * 0.8),
        height: 54,
        fontSize: 20,
        color: palette.muted,
        fontName: palette.fontBody,
      })
    }
  } else if (tpl === 'bullets') {
    const bodyTop = addHeader()
    const bullets = parsed.content.bullets ?? []
    if (bullets.length === 0) {
      throw new Error('COMPOSE_INVALID_CONTENT: `bullets` template requires at least one bullet in content.bullets')
    }
    const bodyH = Math.max(80, H - M - bodyTop)
    const text = bullets.map((b) => `• ${b}`).join('\n')
    const fontSize = bullets.length > 6 ? 15 : 18
    pushText({
      name: 'Bullet List',
      text,
      left: M,
      top: bodyTop,
      width: contentW,
      height: bodyH,
      fontSize,
      color: palette.text,
      fontName: palette.fontBody,
    })
  } else if (tpl === 'card-grid') {
    const bodyTop = addHeader()
    const cards = parsed.content.cards ?? []
    if (cards.length === 0) {
      throw new Error('COMPOSE_INVALID_CONTENT: `card-grid` template requires at least one item in content.cards')
    }
    const cols = cards.length <= 3 ? cards.length : cards.length === 4 ? 2 : 3
    const rows = Math.ceil(cards.length / cols)
    const cells = layoutGrid({
      left: M,
      top: bodyTop,
      width: contentW,
      height: Math.max(120, H - M - bodyTop),
      cols,
      rows,
      gapX: 20,
      gapY: 20,
    })
    for (let i = 0; i < cards.length; i++) {
      const card = cards[i]!
      const cell = cells[i]!
      const { rect, fillHex } = pushCardBox({ name: `Card ${i + 1}`, ...cell })
      const pad = 16
      const titleH = 32
      pushText({
        name: `Card ${i + 1} Title`,
        text: card.title,
        left: rect.left + pad,
        top: rect.top + pad,
        width: rect.width - pad * 2,
        height: titleH,
        fontSize: 18,
        bold: true,
        color: palette.text,
        fontName: palette.fontHeading,
        bgHex: fillHex,
      })
      pushText({
        name: `Card ${i + 1} Body`,
        text: card.body,
        left: rect.left + pad,
        top: rect.top + pad + titleH + 8,
        width: rect.width - pad * 2,
        height: Math.max(32, rect.height - pad * 2 - titleH - 8),
        fontSize: 14,
        color: palette.muted,
        fontName: palette.fontBody,
        bgHex: fillHex,
      })
    }
  } else if (tpl === 'stat-panel') {
    const bodyTop = addHeader()
    const stats = parsed.content.stats ?? []
    if (stats.length === 0) {
      throw new Error('COMPOSE_INVALID_CONTENT: `stat-panel` template requires at least one item in content.stats')
    }
    const cols = Math.min(4, stats.length)
    const rows = Math.ceil(stats.length / cols)
    const cells = layoutGrid({
      left: M,
      top: bodyTop,
      width: contentW,
      height: Math.max(140, H - M - bodyTop),
      cols,
      rows,
      gapX: 20,
      gapY: 20,
    })
    for (let i = 0; i < stats.length; i++) {
      const st = stats[i]!
      const cell = cells[i]!
      const { rect, fillHex } = pushCardBox({ name: `Stat ${i + 1}`, ...cell })
      const pad = 18
      pushText({
        name: `Stat ${i + 1} Value`,
        text: st.value,
        left: rect.left + pad,
        top: rect.top + pad,
        width: rect.width - pad * 2,
        height: 54,
        fontSize: 36,
        bold: true,
        color: palette.accent,
        fontName: palette.fontHeading,
        bgHex: fillHex,
      })
      pushText({
        name: `Stat ${i + 1} Label`,
        text: st.label,
        left: rect.left + pad,
        top: rect.top + pad + 62,
        width: rect.width - pad * 2,
        height: 30,
        fontSize: 16,
        bold: true,
        color: palette.text,
        fontName: palette.fontHeading,
        bgHex: fillHex,
      })
      if (st.detail) {
        pushText({
          name: `Stat ${i + 1} Detail`,
          text: st.detail,
          left: rect.left + pad,
          top: rect.top + pad + 98,
          width: rect.width - pad * 2,
          height: Math.max(30, rect.height - pad * 2 - 98),
          fontSize: 14,
          color: palette.muted,
          fontName: palette.fontBody,
          bgHex: fillHex,
        })
      }
    }
  } else if (tpl === 'two-column') {
    const bodyTop = addHeader()
    if (!parsed.content.leftColumn || !parsed.content.rightColumn) {
      throw new Error('COMPOSE_INVALID_CONTENT: `two-column` template requires both leftColumn and rightColumn')
    }
    const cols = layoutSplit({
      left: M,
      top: bodyTop,
      width: contentW,
      height: Math.max(140, H - M - bodyTop),
      ratios: [1, 1],
      direction: 'horizontal',
      gap: 24,
    })
    const pairs = [
      { label: 'Left', col: parsed.content.leftColumn, rect: cols[0]! },
      { label: 'Right', col: parsed.content.rightColumn, rect: cols[1]! },
    ]
    for (const pair of pairs) {
      const { rect, fillHex } = pushCardBox({ name: `${pair.label} Column`, ...pair.rect })
      const pad = 18
      pushText({
        name: `${pair.label} Heading`,
        text: pair.col.heading,
        left: rect.left + pad,
        top: rect.top + pad,
        width: rect.width - pad * 2,
        height: 34,
        fontSize: 18,
        bold: true,
        color: palette.text,
        fontName: palette.fontHeading,
        bgHex: fillHex,
      })
      pushText({
        name: `${pair.label} Bullets`,
        text: pair.col.bullets.map((b) => `• ${b}`).join('\n'),
        left: rect.left + pad,
        top: rect.top + pad + 42,
        width: rect.width - pad * 2,
        height: Math.max(40, rect.height - pad * 2 - 42),
        fontSize: 15,
        color: palette.text,
        fontName: palette.fontBody,
        bgHex: fillHex,
      })
    }
  } else if (tpl === 'quote') {
    const bodyTop = addHeader()
    const quoteText = parsed.content.quote ?? parsed.content.subtitle
    if (!quoteText) {
      throw new Error('COMPOSE_INVALID_CONTENT: `quote` template requires content.quote')
    }
    const { rect, fillHex } = pushCardBox({
      name: 'Quote Panel',
      left: M,
      top: bodyTop + 12,
      width: contentW,
      height: Math.max(160, H - M - bodyTop - 24),
    })
    pushText({
      name: 'Quote Text',
      text: `“${quoteText}”`,
      left: rect.left + 32,
      top: rect.top + 32,
      width: rect.width - 64,
      height: Math.max(80, rect.height - 104),
      fontSize: 24,
      italic: true,
      color: palette.text,
      fontName: palette.fontHeading,
      bgHex: fillHex,
    })
    if (parsed.content.attribution) {
      pushText({
        name: 'Quote Attribution',
        text: `— ${parsed.content.attribution}`,
        left: rect.left + 32,
        top: rect.top + rect.height - 54,
        width: rect.width - 64,
        height: 30,
        fontSize: 16,
        bold: true,
        color: palette.accent,
        fontName: palette.fontBody,
        bgHex: fillHex,
      })
    }
  } else if (tpl === 'table') {
    const bodyTop = addHeader()
    const headers = parsed.content.headers ?? []
    const rows = parsed.content.rows ?? []
    if (headers.length === 0 || rows.length === 0) {
      throw new Error('COMPOSE_INVALID_CONTENT: `table` template requires content.headers and content.rows')
    }
    const allRows = [headers, ...rows]
    const rect = clampRect({
      left: M,
      top: bodyTop,
      width: contentW,
      height: Math.max(120, H - M - bodyTop),
    })
    ops.push({
      op: 'addTable',
      ...slideRef,
      rows: allRows.length,
      cols: headers.length,
      ...rect,
      values: allRows,
    })
    // Represent table cleanly as summary text in syntheticSlide for offline check/render
    synthShapes.push({
      id: String(nextShapeId++),
      name: 'Data Table',
      ...rect,
      fillHex: palette.surface,
      text: allRows.map((r) => r.join('  |  ')).join('\n'),
      fontSizePt: clampFontSize(14, floor, constraintsApplied, 'Data Table'),
      fontColorHex: ensureAccessibleColor(palette.text, palette.surface, 4.5, constraintsApplied, 'Data Table'),
      ...(palette.fontBody ? { fontFamily: palette.fontBody } : {}),
    })
  } else if (tpl === 'chart') {
    const bodyTop = addHeader()
    const chart = parsed.content.chart
    if (!chart) {
      throw new Error('COMPOSE_INVALID_CONTENT: `chart` template requires content.chart')
    }
    for (const s of chart.series) {
      if (s.values.length !== chart.categories.length) {
        throw new Error(
          `COMPOSE_INVALID_CONTENT: chart series "${s.name}" length (${s.values.length}) does not match categories (${chart.categories.length})`,
        )
      }
    }
    const rect = clampRect({
      left: M,
      top: bodyTop,
      width: contentW,
      height: Math.max(160, H - M - bodyTop),
    })
    // Live executeBatch displays a clean structured data card; offline syntheticSlide
    // emits a native OOXML chart graphicFrame at the exact same safe bounds.
    const panelFill = palette.surface
    ops.push({
      op: 'addShape',
      ...slideRef,
      geometry: 'RoundRectangle',
      name: 'Chart Container',
      ...rect,
      fill: panelFill,
      lineVisible: true,
      lineColor: palette.border,
      lineWeight: 1,
    })
    const summaryLines = chart.categories.map((cat, idx) => {
      const vals = chart.series.map((s) => `${s.name}: ${s.values[idx]}`).join(' | ')
      return `${cat} — ${vals}`
    })
    ops.push({
      op: 'addTextBox',
      ...slideRef,
      name: 'Chart Data Summary',
      text: summaryLines.join('\n'),
      left: rect.left + 20,
      top: rect.top + 20,
      width: Math.max(40, rect.width - 40),
      height: Math.max(60, rect.height - 40),
      font: {
        size: clampFontSize(15, floor, constraintsApplied, 'Chart Data Summary'),
        color: ensureAccessibleColor(palette.text, panelFill, 4.5, constraintsApplied, 'Chart Data Summary'),
        ...(palette.fontBody ? { name: palette.fontBody } : {}),
      },
    })
    synthChart = {
      id: String(nextShapeId++),
      name: 'Chart Data',
      ...rect,
      chartXml: buildSimpleChartXml(chart),
    }
  }

  const validatedOps = BatchPlanSchema.parse(ops)
  const syntheticSlide: SyntheticSlideSpec = {
    backgroundHex: palette.background,
    shapes: synthShapes,
    ...(synthChart ? { chart: synthChart } : {}),
    ...(parsed.content.notes ? { notes: parsed.content.notes } : {}),
  }

  // Record content area bounds checked
  if (contentW > 0 && contentH > 0) {
    constraintsApplied.push(`safe_margin:${M}pt`)
    constraintsApplied.push(`font_floor:${floor}pt`)
  }

  return {
    template: tpl,
    ops: validatedOps,
    syntheticSlide,
    constraintsApplied,
  }
}
