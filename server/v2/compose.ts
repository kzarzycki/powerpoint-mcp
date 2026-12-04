import { z } from 'zod'
import { buildChartXml } from '../chart-builder.ts'
import { HexColorSchema, normalizeHex, wcagContrastRatio } from './deck-model.ts'
import type { SyntheticShapeSpec, SyntheticSlideSpec } from './offline-extractor.ts'
import { type BatchOp, BatchPlanSchema, ChartTypeSchema, layoutGrid, layoutSplit, type RectBounds } from './sdk.ts'

function requireHex(raw: string): string {
  const hex = normalizeHex(raw)
  if (!hex) throw new Error(`INVALID_HEX: "${raw}"`)
  return hex
}

// ---------------------------------------------------------------------------
// Declarative Slide Composition Engine + Full Layout Constraint Kernel
// Supports 8 templates: title, bullets, card-grid, stat-panel, two-column,
// quote, table, chart. Emits validated BatchOp[] (live) + SyntheticSlideSpec
// (offline golden/LibreOffice rendering) with identical native OOXML charts.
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
      type: ChartTypeSchema.default('column'),
      title: z.string().min(1).optional(),
      categories: z.array(z.string().min(1)).min(1),
      series: z
        .array(
          z.object({
            name: z.string().min(1),
            values: z.array(z.number().finite()).min(1),
          }),
        )
        .min(1),
      options: z
        .object({
          stacked: z.boolean().optional(),
          showDataLabels: z.boolean().optional(),
          showLegend: z.boolean().optional(),
          legendPosition: z.enum(['t', 'b', 'l', 'r']).optional(),
        })
        .strict()
        .optional(),
    })
    .optional(),
  notes: z.string().optional(),
})
export type ComposeContent = z.infer<typeof ComposeContentSchema>

export const ComposeSlideInputSchema = z.object({
  template: ComposeTemplateSchema,
  slide: z.number().int().min(1).optional(),
  slideId: z.string().min(1).optional(),
  layoutId: z.string().min(1).optional(),
  content: ComposeContentSchema,
  themeOverride: ComposeThemeOverrideSchema.optional(),
  slideWidth: z.number().positive().default(960),
  slideHeight: z.number().positive().default(540),
  minMarginPt: z.number().min(36).max(120).default(48),
  minFontSizePt: z.number().min(12).max(28).default(14),
  /** Optional unique plan-local slide reference token (e.g. "$created:0") for new slides. */
  slideRefId: z.string().min(1).max(64).optional(),
  /** Optional existing shapes already on the target slide when composing onto an existing slide. */
  existingShapes: z
    .array(
      z.object({
        name: z.string(),
        left: z.number(),
        top: z.number(),
        width: z.number().nonnegative(),
        height: z.number().nonnegative(),
      }),
    )
    .optional(),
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

interface TrackedBox {
  name: string
  rect: RectBounds
  containerName?: string
  isContainer?: boolean
  text?: string
  fontSize?: number
}

/**
 * Estimate required vertical height (in points) for wrapped text inside a box.
 * Uses the same conservative glyph metrics as Tier-1 `text_overflow` linting.
 */
function estimateWrappedTextHeight(text: string, widthPt: number, fontSizePt: number): number {
  const availW = Math.max(8, widthPt - 14.4) // default PowerPoint left+right text margins
  const lineHeight = fontSizePt * 1.25
  const avgCharW = fontSizePt * 0.52
  const charsPerLine = Math.max(1, Math.floor(availW / avgCharW))
  let totalLines = 0
  for (const para of text.split('\n')) {
    totalLines += Math.max(1, Math.ceil(para.length / charsPerLine))
  }
  return Math.round((totalLines * lineHeight + 7.2) * 10) / 10
}

function rectIntersectionArea(a: RectBounds, b: RectBounds): number {
  const x = Math.max(0, Math.min(a.left + a.width, b.left + b.width) - Math.max(a.left, b.left))
  const y = Math.max(0, Math.min(a.top + a.height, b.top + b.height) - Math.max(a.top, b.top))
  return x * y
}

function roundRect(r: RectBounds): RectBounds {
  return {
    left: Math.round(r.left * 100) / 100,
    top: Math.round(r.top * 100) / 100,
    width: Math.round(r.width * 100) / 100,
    height: Math.round(r.height * 100) / 100,
  }
}

/**
 * Full layout constraint verifier:
 * 1. Every shape fits strictly inside safe margins [M, W-M] x [M, H-M].
 * 2. Every child fits strictly inside its parent container.
 * 3. No unintended overlap between any non-parent/child pair of shapes.
 * 4. Text fits within its allocated box height (catches long-content overflow).
 * Throws `COMPOSE_LAYOUT_OVERFLOW` if any geometric constraint is violated.
 */
function validateComposedLayout(
  boxes: TrackedBox[],
  slideWidth: number,
  slideHeight: number,
  margin: number,
  existingShapes: Array<{ name: string; left: number; top: number; width: number; height: number }> = [],
): void {
  const containersByName = new Map<string, TrackedBox>()
  for (const b of boxes) {
    if (b.isContainer) containersByName.set(b.name, b)
  }

  const EPS = 0.5
  for (const b of boxes) {
    const r = b.rect
    if (r.width <= 0 || r.height <= 0) {
      throw new Error(
        `COMPOSE_LAYOUT_OVERFLOW: "${b.name}" has non-positive dimensions (${r.width}x${r.height}pt) on ${slideWidth}x${slideHeight}pt canvas`,
      )
    }
    if (
      r.left < margin - EPS ||
      r.top < margin - EPS ||
      r.left + r.width > slideWidth - margin + EPS ||
      r.top + r.height > slideHeight - margin + EPS
    ) {
      throw new Error(
        `COMPOSE_LAYOUT_OVERFLOW: "${b.name}" (${r.left},${r.top},${r.width}x${r.height}pt) exceeds safe content region [${margin}..${slideWidth - margin}]x[${margin}..${slideHeight - margin}]pt`,
      )
    }
    if (b.containerName) {
      const parent = containersByName.get(b.containerName)
      if (parent) {
        const p = parent.rect
        if (
          r.left < p.left - EPS ||
          r.top < p.top - EPS ||
          r.left + r.width > p.left + p.width + EPS ||
          r.top + r.height > p.top + p.height + EPS
        ) {
          throw new Error(
            `COMPOSE_LAYOUT_OVERFLOW: "${b.name}" (${r.left},${r.top},${r.width}x${r.height}pt) overflows container "${parent.name}" (${p.left},${p.top},${p.width}x${p.height}pt)`,
          )
        }
      }
    }
    if (b.text && b.fontSize) {
      const neededH = estimateWrappedTextHeight(b.text, r.width, b.fontSize)
      if (neededH > r.height * 1.02) {
        throw new Error(
          `COMPOSE_LAYOUT_OVERFLOW: Text in "${b.name}" requires ~${neededH}pt height at ${b.fontSize}pt, exceeding box height ${r.height}pt`,
        )
      }
    }
  }

  for (let i = 0; i < boxes.length; i++) {
    for (let j = i + 1; j < boxes.length; j++) {
      const a = boxes[i]!
      const b = boxes[j]!
      if (a.containerName === b.name || b.containerName === a.name) continue
      const ov = rectIntersectionArea(a.rect, b.rect)
      if (ov > 1) {
        throw new Error(
          `COMPOSE_LAYOUT_OVERFLOW: "${a.name}" overlaps "${b.name}" by ${Math.round(ov)}pt² (non-overlapping layout violated)`,
        )
      }
    }
  }

  for (const existing of existingShapes) {
    if (existing.width <= 0 || existing.height <= 0) continue
    for (const b of boxes) {
      const ov = rectIntersectionArea(b.rect, existing)
      if (ov > 1) {
        throw new Error(
          `COMPOSE_LAYOUT_OVERFLOW: Newly composed "${b.name}" overlaps existing slide shape "${existing.name}" by ${Math.round(ov)}pt². Compose onto a new/blank slide or clear overlapping shapes first.`,
        )
      }
    }
  }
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
 * font floor enforcement, reflow + full non-overlap validation, and WCAG-verified contrast.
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

  if (contentW < 220 || contentH < 160) {
    throw new Error(
      `COMPOSE_LAYOUT_OVERFLOW: Canvas ${W}x${H}pt with ${M}pt margins leaves only ${contentW}x${contentH}pt usable area (minimum 220x160pt required)`,
    )
  }

  const ops: BatchOp[] = []
  const synthShapes: SyntheticShapeSpec[] = []
  const trackedBoxes: TrackedBox[] = []
  let synthChart: SyntheticSlideSpec['chart']
  let nextShapeId = 2

  const hasExistingTarget = parsed.slide !== undefined || parsed.slideId !== undefined
  const createdRefId = parsed.slideRefId ?? '$created:0'
  const slideRef: { slide?: number; slideId?: string } =
    parsed.slide !== undefined
      ? { slide: parsed.slide }
      : parsed.slideId !== undefined
        ? { slideId: parsed.slideId }
        : { slideId: createdRefId }

  if (!hasExistingTarget) {
    ops.push({
      op: 'addSlide',
      refId: createdRefId,
      ...(parsed.layoutId ? { layoutId: parsed.layoutId } : {}),
    })
  }

  ops.push({ op: 'setBackground', ...slideRef, color: palette.background })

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
    containerName?: string
  }) => {
    const rect = roundRect(spec)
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
    trackedBoxes.push({
      name: spec.name,
      rect,
      ...(spec.containerName ? { containerName: spec.containerName } : {}),
      text: spec.text,
      fontSize: size,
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
    const rect = roundRect(spec)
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
    trackedBoxes.push({
      name: spec.name,
      rect,
      isContainer: true,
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
        height: 26,
        fontSize: Math.max(floor, 14),
        bold: true,
        color: palette.accent,
        fontName: palette.fontHeading,
      })
      cursorY += 30
    }
    const titleSize = 28
    const titleNeeded = estimateWrappedTextHeight(parsed.content.title, contentW, titleSize)
    const titleH = Math.max(44, Math.min(88, Math.ceil(titleNeeded)))
    pushText({
      name: 'Slide Title',
      text: parsed.content.title,
      left: M,
      top: cursorY,
      width: contentW,
      height: titleH,
      fontSize: titleSize,
      bold: true,
      color: palette.text,
      fontName: palette.fontHeading,
    })
    cursorY += titleH + 6
    if (parsed.content.subtitle) {
      const subSize = 16
      const subNeeded = estimateWrappedTextHeight(parsed.content.subtitle, contentW, subSize)
      const subH = Math.max(28, Math.min(56, Math.ceil(subNeeded)))
      pushText({
        name: 'Slide Subtitle',
        text: parsed.content.subtitle,
        left: M,
        top: cursorY,
        width: contentW,
        height: subH,
        fontSize: subSize,
        color: palette.muted,
        fontName: palette.fontBody,
      })
      cursorY += subH + 10
    } else {
      cursorY += 12
    }
    return cursorY
  }

  const tpl = parsed.template

  if (tpl === 'title') {
    const titleSize = 40
    const titleNeeded = estimateWrappedTextHeight(parsed.content.title, contentW, titleSize)
    const titleH = Math.max(58, Math.ceil(titleNeeded) + 4)
    const subtitleH = parsed.content.subtitle
      ? Math.max(36, Math.ceil(estimateWrappedTextHeight(parsed.content.subtitle, Math.round(contentW * 0.85), 20)) + 4)
      : 0
    const totalBlockH = 10 + 20 + titleH + (subtitleH > 0 ? 14 + subtitleH : 0)
    const blockTop = Math.max(M, Math.round((H - totalBlockH) * 0.44))

    const accentRect = roundRect({ left: M, top: blockTop, width: 72, height: 10 })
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
    trackedBoxes.push({ name: 'Accent Bar', rect: accentRect })

    const titleTop = accentRect.top + 24
    pushText({
      name: 'Deck Title',
      text: parsed.content.title,
      left: M,
      top: titleTop,
      width: contentW,
      height: titleH,
      fontSize: titleSize,
      bold: true,
      color: palette.text,
      fontName: palette.fontHeading,
    })
    if (parsed.content.subtitle) {
      pushText({
        name: 'Deck Subtitle',
        text: parsed.content.subtitle,
        left: M,
        top: titleTop + titleH + 14,
        width: Math.round(contentW * 0.85),
        height: subtitleH,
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
    const bodyH = H - M - bodyTop
    if (bodyH < 60) {
      throw new Error(`COMPOSE_LAYOUT_OVERFLOW: Insufficient vertical space (${bodyH}pt) for bullet list`)
    }
    const text = bullets.map((b) => `• ${b}`).join('\n')
    // Reflow font size down toward floor if needed so bullets fit cleanly
    let fontSize = bullets.length > 6 ? 15 : 18
    while (fontSize > floor && estimateWrappedTextHeight(text, contentW, fontSize) > bodyH) {
      fontSize -= 1
    }
    if (fontSize < (bullets.length > 6 ? 15 : 18)) {
      constraintsApplied.push(`reflow_font_size:Bullet List (${fontSize}pt)`)
    }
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
    const availH = H - M - bodyTop
    if (availH < 100) {
      throw new Error(`COMPOSE_LAYOUT_OVERFLOW: Insufficient vertical space (${availH}pt) for card-grid`)
    }

    // Try balanced column layouts & reflow padding/gaps to fit every card and its text cleanly
    const preferredCols = cards.length <= 3 ? cards.length : cards.length === 4 ? 2 : 3
    const candidateCols = [preferredCols, ...[4, 3, 2, 1].filter((c) => c !== preferredCols && c <= cards.length)]
    const candidateConfigs: Array<{
      cols: number
      gapX: number
      gapY: number
      pad: number
      titleSize: number
      bodySize: number
    }> = []
    for (const cols of candidateCols) {
      candidateConfigs.push({ cols, gapX: 20, gapY: 20, pad: 20, titleSize: 19, bodySize: Math.max(floor, 15) })
      candidateConfigs.push({ cols, gapX: 16, gapY: 16, pad: 16, titleSize: 18, bodySize: Math.max(floor, 14) })
      candidateConfigs.push({ cols, gapX: 12, gapY: 12, pad: 12, titleSize: Math.max(floor, 16), bodySize: floor })
    }

    let chosen: {
      cells: RectBounds[]
      pad: number
      titleSize: number
      bodySize: number
      titleH: number
      innerGap: number
      reflowed: boolean
    } | null = null

    for (let cIdx = 0; cIdx < candidateConfigs.length; cIdx++) {
      const cfg = candidateConfigs[cIdx]!
      const rows = Math.ceil(cards.length / cfg.cols)
      const cellW = (contentW - cfg.gapX * (cfg.cols - 1)) / cfg.cols
      if (cellW < 140) continue

      const innerW = cellW - cfg.pad * 2
      const maxTitleH = Math.max(
        28,
        ...cards.map((c) => Math.ceil(estimateWrappedTextHeight(c.title, innerW, cfg.titleSize))),
      )
      const maxBodyH = Math.max(
        36,
        ...cards.map((c) => Math.ceil(estimateWrappedTextHeight(c.body, innerW, cfg.bodySize))),
      )
      const innerGap = 8
      const minCardH = cfg.pad * 2 + maxTitleH + innerGap + maxBodyH
      const maxRowH = (availH - cfg.gapY * (rows - 1)) / rows
      if (maxRowH < minCardH) continue

      // Visual balance (Codex multimodal visual feedback):
      // For a single row of cards, cap card height to a crisp balanced proportion instead of
      // stretching to a tall empty gray void, and vertically position cleanly in the body zone.
      let gridH = availH
      let gridTop = bodyTop
      if (rows === 1) {
        const balancedH = Math.min(availH, minCardH)
        gridH = balancedH
        gridTop = bodyTop + 12
      }

      const cells = layoutGrid({
        left: M,
        top: gridTop,
        width: contentW,
        height: gridH,
        cols: cfg.cols,
        rows,
        gapX: cfg.gapX,
        gapY: cfg.gapY,
      })
      chosen = {
        cells,
        pad: cfg.pad,
        titleSize: cfg.titleSize,
        bodySize: cfg.bodySize,
        titleH: maxTitleH,
        innerGap,
        reflowed: cIdx > 0,
      }
      break
    }

    if (!chosen) {
      throw new Error(
        `COMPOSE_LAYOUT_OVERFLOW: Cannot fit ${cards.length} cards without overlap/overflow in ${contentW}x${availH}pt body region on ${W}x${H}pt canvas`,
      )
    }
    if (chosen.reflowed) {
      constraintsApplied.push(`reflow_grid:card-grid (${cards.length} cards)`)
    }

    for (let i = 0; i < cards.length; i++) {
      const card = cards[i]!
      const cell = chosen.cells[i]!
      const cardName = `Card ${i + 1}`
      const { rect, fillHex } = pushCardBox({ name: cardName, ...cell })
      const innerW = rect.width - chosen.pad * 2
      const bodyBoxTop = rect.top + chosen.pad + chosen.titleH + chosen.innerGap
      const bodyBoxH = rect.top + rect.height - chosen.pad - bodyBoxTop
      pushText({
        name: `${cardName} Title`,
        text: card.title,
        left: rect.left + chosen.pad,
        top: rect.top + chosen.pad,
        width: innerW,
        height: chosen.titleH,
        fontSize: chosen.titleSize,
        bold: true,
        color: palette.text,
        fontName: palette.fontHeading,
        bgHex: fillHex,
        containerName: cardName,
      })
      pushText({
        name: `${cardName} Body`,
        text: card.body,
        left: rect.left + chosen.pad,
        top: bodyBoxTop,
        width: innerW,
        height: bodyBoxH,
        fontSize: chosen.bodySize,
        color: palette.muted,
        fontName: palette.fontBody,
        bgHex: fillHex,
        containerName: cardName,
      })
    }
  } else if (tpl === 'stat-panel') {
    const bodyTop = addHeader()
    const stats = parsed.content.stats ?? []
    if (stats.length === 0) {
      throw new Error('COMPOSE_INVALID_CONTENT: `stat-panel` template requires at least one item in content.stats')
    }
    const availH = H - M - bodyTop
    if (availH < 120) {
      throw new Error(`COMPOSE_LAYOUT_OVERFLOW: Insufficient vertical space (${availH}pt) for stat-panel`)
    }

    const preferredCols = stats.length <= 3 ? stats.length : stats.length === 4 ? 2 : 3
    const candidateCols = [preferredCols, ...[4, 3, 2, 1].filter((c) => c !== preferredCols && c <= stats.length)]
    const candidateConfigs: Array<{
      cols: number
      gapX: number
      gapY: number
      pad: number
      valSize: number
      labelSize: number
      detailSize: number
    }> = []
    for (const cols of candidateCols) {
      candidateConfigs.push({
        cols,
        gapX: 20,
        gapY: 20,
        pad: 22,
        valSize: 42,
        labelSize: 18,
        detailSize: Math.max(floor, 15),
      })
      candidateConfigs.push({
        cols,
        gapX: 16,
        gapY: 16,
        pad: 18,
        valSize: 36,
        labelSize: 16,
        detailSize: Math.max(floor, 14),
      })
      candidateConfigs.push({
        cols,
        gapX: 12,
        gapY: 12,
        pad: 12,
        valSize: 28,
        labelSize: Math.max(floor, 15),
        detailSize: floor,
      })
    }

    let chosen: {
      cells: RectBounds[]
      pad: number
      valSize: number
      valH: number
      labelSize: number
      labelH: number
      detailSize: number
      reflowed: boolean
    } | null = null

    for (let cIdx = 0; cIdx < candidateConfigs.length; cIdx++) {
      const cfg = candidateConfigs[cIdx]!
      const rows = Math.ceil(stats.length / cfg.cols)
      const cellW = (contentW - cfg.gapX * (cfg.cols - 1)) / cfg.cols
      if (cellW < 140) continue

      const innerW = cellW - cfg.pad * 2
      const valH = Math.max(44, ...stats.map((s) => Math.ceil(estimateWrappedTextHeight(s.value, innerW, cfg.valSize))))
      const labelH = Math.max(
        28,
        ...stats.map((s) => Math.ceil(estimateWrappedTextHeight(s.label, innerW, cfg.labelSize))),
      )
      const detailH = Math.max(
        0,
        ...stats.map((s) => (s.detail ? Math.ceil(estimateWrappedTextHeight(s.detail, innerW, cfg.detailSize)) : 0)),
      )
      const minCardH = cfg.pad * 2 + valH + 6 + labelH + (detailH > 0 ? 6 + detailH : 0)
      const maxRowH = (availH - cfg.gapY * (rows - 1)) / rows
      if (maxRowH < minCardH) continue

      let gridH = availH
      let gridTop = bodyTop
      if (rows === 1) {
        const balancedH = Math.min(availH, minCardH)
        gridH = balancedH
        gridTop = bodyTop + 12
      }

      const cells = layoutGrid({
        left: M,
        top: gridTop,
        width: contentW,
        height: gridH,
        cols: cfg.cols,
        rows,
        gapX: cfg.gapX,
        gapY: cfg.gapY,
      })
      chosen = {
        cells,
        pad: cfg.pad,
        valSize: cfg.valSize,
        valH,
        labelSize: cfg.labelSize,
        labelH,
        detailSize: cfg.detailSize,
        reflowed: cIdx > 0,
      }
      break
    }

    if (!chosen) {
      throw new Error(
        `COMPOSE_LAYOUT_OVERFLOW: Cannot fit ${stats.length} stat panels without overlap/overflow in ${contentW}x${availH}pt body region`,
      )
    }
    if (chosen.reflowed) {
      constraintsApplied.push(`reflow_grid:stat-panel (${stats.length} stats)`)
    }

    for (let i = 0; i < stats.length; i++) {
      const st = stats[i]!
      const cell = chosen.cells[i]!
      const cardName = `Stat ${i + 1}`
      const { rect, fillHex } = pushCardBox({ name: cardName, ...cell })
      const innerW = rect.width - chosen.pad * 2
      const valTop = rect.top + chosen.pad
      const labelTop = valTop + chosen.valH + 6
      pushText({
        name: `${cardName} Value`,
        text: st.value,
        left: rect.left + chosen.pad,
        top: valTop,
        width: innerW,
        height: chosen.valH,
        fontSize: chosen.valSize,
        bold: true,
        color: palette.accent,
        fontName: palette.fontHeading,
        bgHex: fillHex,
        containerName: cardName,
      })
      pushText({
        name: `${cardName} Label`,
        text: st.label,
        left: rect.left + chosen.pad,
        top: labelTop,
        width: innerW,
        height: chosen.labelH,
        fontSize: chosen.labelSize,
        bold: true,
        color: palette.text,
        fontName: palette.fontHeading,
        bgHex: fillHex,
        containerName: cardName,
      })
      if (st.detail) {
        const detailTop = labelTop + chosen.labelH + 6
        const detailBoxH = rect.top + rect.height - chosen.pad - detailTop
        pushText({
          name: `${cardName} Detail`,
          text: st.detail,
          left: rect.left + chosen.pad,
          top: detailTop,
          width: innerW,
          height: detailBoxH,
          fontSize: chosen.detailSize,
          color: palette.muted,
          fontName: palette.fontBody,
          bgHex: fillHex,
          containerName: cardName,
        })
      }
    }
  } else if (tpl === 'two-column') {
    const bodyTop = addHeader()
    if (!parsed.content.leftColumn || !parsed.content.rightColumn) {
      throw new Error('COMPOSE_INVALID_CONTENT: `two-column` template requires both leftColumn and rightColumn')
    }
    const availH = H - M - bodyTop
    if (availH < 110) {
      throw new Error(`COMPOSE_LAYOUT_OVERFLOW: Insufficient vertical space (${availH}pt) for two-column layout`)
    }
    const pad = 22
    const colW = (contentW - 24) / 2
    const innerW = colW - pad * 2
    const rawCols = [
      { label: 'Left', col: parsed.content.leftColumn },
      { label: 'Right', col: parsed.content.rightColumn },
    ]
    const headingHs = rawCols.map(({ col }) =>
      Math.max(30, Math.ceil(estimateWrappedTextHeight(col.heading, innerW, 19))),
    )
    const sharedHeadingH = Math.max(...headingHs)
    const maxBulletsH = availH - pad * 2 - sharedHeadingH - 12
    const airyTexts = rawCols.map(({ col }) => col.bullets.map((b) => `• ${b}`).join('\n\n'))
    const compactTexts = rawCols.map(({ col }) => col.bullets.map((b) => `• ${b}`).join('\n'))
    let bulletSize = 15
    const bothFitAiry = airyTexts.every((t) => estimateWrappedTextHeight(t, innerW, bulletSize) <= maxBulletsH)
    const chosenTexts = bothFitAiry ? airyTexts : compactTexts
    if (!bothFitAiry) {
      while (
        bulletSize > floor &&
        chosenTexts.some((t) => estimateWrappedTextHeight(t, innerW, bulletSize) > maxBulletsH)
      ) {
        bulletSize -= 1
      }
    }
    const prepared = rawCols.map(({ label, col }, idx) => {
      const bulletText = chosenTexts[idx]!
      const bulletsNeededH = Math.ceil(estimateWrappedTextHeight(bulletText, innerW, bulletSize))
      const neededCardH = pad * 2 + sharedHeadingH + 12 + bulletsNeededH
      return { label, col, headingH: sharedHeadingH, bulletText, bulletSize, neededCardH }
    })
    const cardH = Math.min(availH, Math.max(...prepared.map((p) => p.neededCardH)))
    const cols = layoutSplit({
      left: M,
      top: bodyTop + 12,
      width: contentW,
      height: cardH,
      ratios: [1, 1],
      direction: 'horizontal',
      gap: 24,
    })
    for (let i = 0; i < prepared.length; i++) {
      const p = prepared[i]!
      const colName = `${p.label} Column`
      const { rect, fillHex } = pushCardBox({ name: colName, ...cols[i]! })
      const bulletsTop = rect.top + pad + p.headingH + 12
      const bulletsH = rect.top + rect.height - pad - bulletsTop
      pushText({
        name: `${p.label} Heading`,
        text: p.col.heading,
        left: rect.left + pad,
        top: rect.top + pad,
        width: innerW,
        height: p.headingH,
        fontSize: 19,
        bold: true,
        color: palette.text,
        fontName: palette.fontHeading,
        bgHex: fillHex,
        containerName: colName,
      })
      pushText({
        name: `${p.label} Bullets`,
        text: p.bulletText,
        left: rect.left + pad,
        top: bulletsTop,
        width: innerW,
        height: bulletsH,
        fontSize: p.bulletSize,
        color: palette.text,
        fontName: palette.fontBody,
        bgHex: fillHex,
        containerName: colName,
      })
    }
  } else if (tpl === 'quote') {
    const bodyTop = addHeader()
    const quoteText = parsed.content.quote ?? parsed.content.subtitle
    if (!quoteText) {
      throw new Error('COMPOSE_INVALID_CONTENT: `quote` template requires content.quote')
    }
    const availH = H - M - bodyTop
    const panelH = Math.min(availH, Math.max(180, Math.min(280, Math.round(availH * 0.78))))
    const panelTop = bodyTop + Math.round((availH - panelH) * 0.35)
    const panelName = 'Quote Panel'
    const { rect, fillHex } = pushCardBox({
      name: panelName,
      left: M,
      top: panelTop,
      width: contentW,
      height: panelH,
    })
    const innerW = rect.width - 64
    const attrReserve = parsed.content.attribution ? 48 : 0
    const quoteBoxH = rect.height - 64 - attrReserve
    let quoteFontSize = 24
    const formattedQuote = `“${quoteText}”`
    while (quoteFontSize > floor && estimateWrappedTextHeight(formattedQuote, innerW, quoteFontSize) > quoteBoxH) {
      quoteFontSize -= 2
    }
    pushText({
      name: 'Quote Text',
      text: formattedQuote,
      left: rect.left + 32,
      top: rect.top + 28,
      width: innerW,
      height: quoteBoxH,
      fontSize: quoteFontSize,
      italic: true,
      color: palette.text,
      fontName: palette.fontHeading,
      bgHex: fillHex,
      containerName: panelName,
    })
    if (parsed.content.attribution) {
      pushText({
        name: 'Quote Attribution',
        text: `— ${parsed.content.attribution}`,
        left: rect.left + 32,
        top: rect.top + rect.height - 54,
        width: innerW,
        height: 30,
        fontSize: 16,
        bold: true,
        color: palette.accent,
        fontName: palette.fontBody,
        bgHex: fillHex,
        containerName: panelName,
      })
    }
  } else if (tpl === 'table') {
    const bodyTop = addHeader()
    const headers = parsed.content.headers ?? []
    const rows = parsed.content.rows ?? []
    if (headers.length === 0 || rows.length === 0) {
      throw new Error('COMPOSE_INVALID_CONTENT: `table` template requires content.headers and content.rows')
    }
    const availH = H - M - bodyTop
    const allRows = [headers, ...rows]
    const minTableH = Math.min(availH, allRows.length * 28)
    if (availH < 80 || availH < allRows.length * 22) {
      throw new Error(
        `COMPOSE_LAYOUT_OVERFLOW: Table with ${allRows.length} rows cannot fit in ${availH}pt vertical space`,
      )
    }
    const rect = roundRect({
      left: M,
      top: bodyTop,
      width: contentW,
      height: Math.max(minTableH, Math.min(availH, allRows.length * 42)),
    })
    // Validate table cell dimensions & per-cell text fit (P1-E)
    const colCount = headers.length
    const cellW = rect.width / colCount
    const cellH = rect.height / allRows.length
    if (cellW < 40) {
      throw new Error(
        `COMPOSE_LAYOUT_OVERFLOW: Table with ${colCount} columns leaves only ${Math.round(cellW)}pt per column (min 40pt)`,
      )
    }
    let tableFontSize = Math.max(floor, 14)
    const cellsFitAt = (fs: number): { ok: boolean; row?: number; col?: number; needed?: number } => {
      for (let rIdx = 0; rIdx < allRows.length; rIdx++) {
        const row = allRows[rIdx]!
        for (let cIdx = 0; cIdx < colCount; cIdx++) {
          const cellText = row[cIdx] ?? ''
          if (!cellText) continue
          const needed = estimateWrappedTextHeight(cellText, cellW, fs)
          if (needed > cellH * 1.02) {
            return { ok: false, row: rIdx + 1, col: cIdx + 1, needed }
          }
        }
      }
      return { ok: true }
    }
    let fitCheck = cellsFitAt(tableFontSize)
    while (!fitCheck.ok && tableFontSize > floor) {
      tableFontSize -= 1
      fitCheck = cellsFitAt(tableFontSize)
    }
    if (!fitCheck.ok) {
      throw new Error(
        `COMPOSE_LAYOUT_OVERFLOW: Table cell (${fitCheck.row},${fitCheck.col}) requires ~${fitCheck.needed}pt height at ${tableFontSize}pt, exceeding cell height ${Math.round(cellH)}pt (cell width ${Math.round(cellW)}pt)`,
      )
    }
    const resolvedTableFontSize = clampFontSize(tableFontSize, floor, constraintsApplied, 'Data Table')
    const resolvedTableColor = ensureAccessibleColor(
      palette.text,
      palette.surface,
      4.5,
      constraintsApplied,
      'Data Table',
    )
    ops.push({
      op: 'addTable',
      ...slideRef,
      rows: allRows.length,
      cols: headers.length,
      ...rect,
      values: allRows,
      font: {
        size: resolvedTableFontSize,
        color: resolvedTableColor,
        ...(palette.fontBody ? { name: palette.fontBody } : {}),
      },
    })
    synthShapes.push({
      id: String(nextShapeId++),
      name: 'Data Table',
      ...rect,
      fillHex: palette.surface,
      text: allRows.map((r) => r.join('  |  ')).join('\n'),
      fontSizePt: resolvedTableFontSize,
      fontColorHex: resolvedTableColor,
      ...(palette.fontBody ? { fontFamily: palette.fontBody } : {}),
    })
    trackedBoxes.push({ name: 'Data Table', rect })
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
    const availH = H - M - bodyTop
    if (availH < 140) {
      throw new Error(`COMPOSE_LAYOUT_OVERFLOW: Insufficient vertical space (${availH}pt) for chart`)
    }
    const rect = roundRect({
      left: M,
      top: bodyTop,
      width: contentW,
      height: availH,
    })
    const chartTitle = chart.title ?? parsed.content.title
    // Emit the real native OOXML `insertChart` op so live PowerPoint AND offline rendering
    // produce identical native OOXML charts from `server/chart-builder.ts`!
    ops.push({
      op: 'insertChart',
      ...slideRef,
      chartType: chart.type,
      title: chartTitle,
      categories: chart.categories,
      series: chart.series,
      ...rect,
      ...(chart.options ? { options: chart.options } : {}),
    })
    synthChart = {
      id: String(nextShapeId++),
      name: 'Chart 1',
      ...rect,
      chartXml: buildChartXml(chart.type, chartTitle, chart.categories, chart.series, chart.options),
    }
    trackedBoxes.push({ name: 'Chart 1', rect })
  }

  // Emit speaker notes if provided so live composed slides match offline slides
  if (parsed.content.notes !== undefined) {
    ops.push({
      op: 'setNotes',
      ...slideRef,
      text: parsed.content.notes,
    })
  }

  // Run full geometric, existing-shape non-overlap & text-fit constraint validation BEFORE returning plan
  validateComposedLayout(trackedBoxes, W, H, M, parsed.existingShapes)

  const validatedOps = BatchPlanSchema.parse(ops)
  const syntheticSlide: SyntheticSlideSpec = {
    backgroundHex: palette.background,
    shapes: synthShapes,
    ...(synthChart ? { chart: synthChart } : {}),
    ...(parsed.content.notes ? { notes: parsed.content.notes } : {}),
  }

  constraintsApplied.push(`safe_margin:${M}pt`)
  constraintsApplied.push(`font_floor:${floor}pt`)
  constraintsApplied.push(`layout_verified:${trackedBoxes.length}_boxes`)

  return {
    template: tpl,
    ops: validatedOps,
    syntheticSlide,
    constraintsApplied,
  }
}
