import { z } from 'zod'
import {
  type Bounds,
  colorDistanceRgb,
  type DeckModel,
  type ResolvedFill,
  type ShapeModel,
  type SlideModel,
  wcagContrastRatio,
} from './deck-model.ts'
import {
  type QualityProfile,
  type QualityProfileInput,
  type QualityRuleId,
  type RuleSeverity,
  resolveQualityProfile,
} from './quality-profile.ts'

// ---------------------------------------------------------------------------
// Tier-1 Deterministic Finding & Report types
// ---------------------------------------------------------------------------

export type FindingConfidence = 'confirmed' | 'suspected' | 'unevaluated'

export interface QualityFinding {
  ruleId: QualityRuleId
  severity: Exclude<RuleSeverity, 'off'>
  confidence: FindingConfidence
  slide: number
  shapeIds: string[]
  message: string
  measured?: number | string
  threshold?: number | string
}

export interface QualityReport {
  revision: string
  profile: string
  passed: boolean
  summary: {
    slidesChecked: number
    errors: number
    warnings: number
    info: number
    unevaluated: number
  }
  findings: QualityFinding[]
}

const DEFAULT_SEVERITIES: Record<QualityRuleId, Exclude<RuleSeverity, 'off'>> = {
  bounds: 'error',
  margin: 'warn',
  overlap: 'warn',
  alignment: 'warn',
  contrast: 'error',
  palette: 'warn',
  typography_floor: 'error',
  typography_font: 'warn',
  empty_text: 'error',
  unused_placeholder: 'warn',
  tiny_shape: 'warn',
  background_cover: 'error',
  text_overflow: 'warn',
  chart_structure: 'error',
}

const DEFAULT_PLACEHOLDER_PATTERNS = [
  /^click to add (title|subtitle|text)$/i,
  /^lorem ipsum/i,
  /^\[insert .+\]$/i,
  /^placeholder$/i,
]

function effectiveSeverity(
  ruleId: QualityRuleId,
  profile: QualityProfile,
  fallback?: Exclude<RuleSeverity, 'off'>,
): Exclude<RuleSeverity, 'off'> | null {
  const override = profile.ruleSeverities?.[ruleId]
  if (override === 'off') return null
  if (override) return override
  if (ruleId === 'palette' && (profile.paletteStrict || (profile.brandPalette && profile.brandPalette.length > 0))) {
    return 'error'
  }
  return fallback ?? DEFAULT_SEVERITIES[ruleId]
}

function intersectionArea(a: Bounds, b: Bounds): number {
  const xOverlap = Math.max(0, Math.min(a.left + a.width, b.left + b.width) - Math.max(a.left, b.left))
  const yOverlap = Math.max(0, Math.min(a.top + a.height, b.top + b.height) - Math.max(a.top, b.top))
  return xOverlap * yOverlap
}

function area(b: Bounds): number {
  return Math.max(0, b.width) * Math.max(0, b.height)
}

function extractSolidHex(fill: ResolvedFill): { hex: string; opaque: boolean } | null {
  if (fill.kind === 'solid' && fill.color.status === 'resolved') {
    const opaque = fill.color.alpha === undefined || fill.color.alpha >= 0.9
    return { hex: fill.color.hex, opaque }
  }
  return null
}

/**
 * Determine the effective solid background color behind a shape:
 * 1. Own opaque solid fill
 * 2. Topmost opaque container shape behind it (by zOrder) covering ≥80% of the shape
 * 3. Slide background
 */
function resolveEffectiveBackground(
  shape: ShapeModel,
  slide: SlideModel,
): { status: 'resolved'; hex: string } | { status: 'unresolved'; reason: string } {
  const own = extractSolidHex(shape.fill)
  if (own?.opaque) return { status: 'resolved', hex: own.hex }
  if (shape.fill.kind === 'gradient' || shape.fill.kind === 'picture' || shape.fill.kind === 'pattern') {
    return { status: 'unresolved', reason: `Shape fill is ${shape.fill.kind}` }
  }
  if (shape.fill.kind === 'solid' && !own?.opaque) {
    return { status: 'unresolved', reason: 'Shape fill is semi-transparent' }
  }

  // Check container shapes behind this shape
  const sArea = area(shape.bounds)
  if (sArea > 0) {
    const candidates = slide.shapes
      .filter((other) => other.id !== shape.id && other.zOrder < shape.zOrder)
      .sort((a, b) => b.zOrder - a.zOrder)
    for (const bgShape of candidates) {
      const overlap = intersectionArea(shape.bounds, bgShape.bounds)
      if (overlap / sArea >= 0.8) {
        const bgSolid = extractSolidHex(bgShape.fill)
        if (bgSolid?.opaque) return { status: 'resolved', hex: bgSolid.hex }
        if (bgShape.fill.kind === 'gradient' || bgShape.fill.kind === 'picture') {
          return {
            status: 'unresolved',
            reason: `Underlying container "${bgShape.name}" has ${bgShape.fill.kind} fill`,
          }
        }
      }
    }
  }

  const slideSolid = extractSolidHex(slide.background)
  if (slideSolid?.opaque) return { status: 'resolved', hex: slideSolid.hex }
  return { status: 'unresolved', reason: `Slide background is ${slide.background.kind}` }
}

function estimateTextHeightPt(shape: ShapeModel): { estimated: number; available: number } | null {
  if (!shape.text) return null
  const text = shape.text.fullText.trim()
  if (!text) return null
  const m = shape.text.marginsPt ?? { left: 7.2, right: 7.2, top: 3.6, bottom: 3.6 }
  const availW = Math.max(1, shape.bounds.width - m.left - m.right)
  const availH = Math.max(1, shape.bounds.height - m.top - m.bottom)

  let totalH = 0
  for (const para of shape.text.paragraphs) {
    const maxFont = para.runs.reduce((acc, r) => Math.max(acc, r.fontSizePt ?? 16), 16)
    const lineHeight = maxFont * 1.25
    const avgCharWidth = maxFont * 0.52
    const charsPerLine = Math.max(1, Math.floor(availW / avgCharWidth))
    const segments = para.text.split('\n')
    for (const seg of segments) {
      const lines = Math.max(1, Math.ceil(seg.length / charsPerLine))
      totalH += lines * lineHeight
    }
  }
  return { estimated: Math.round(totalH * 10) / 10, available: Math.round(availH * 10) / 10 }
}

/**
 * Pure deterministic Tier-1 linter over a normalized DeckModel IR.
 */
export function lintDeckModel(
  deck: DeckModel,
  profileInput?: QualityProfileInput,
  options?: { slides?: number[]; rules?: QualityRuleId[] },
): QualityReport {
  const profile = resolveQualityProfile(profileInput)
  const slideSet = options?.slides ? new Set(options.slides) : null
  const ruleSet = options?.rules ? new Set(options.rules) : null
  const findings: QualityFinding[] = []

  const isEnabled = (ruleId: QualityRuleId): Exclude<RuleSeverity, 'off'> | null => {
    if (ruleSet && !ruleSet.has(ruleId)) return null
    return effectiveSeverity(ruleId, profile)
  }

  const targetSlides = slideSet ? deck.slides.filter((s) => slideSet.has(s.slide)) : deck.slides
  const slideArea = deck.slideWidth * deck.slideHeight

  for (const slide of targetSlides) {
    const theme = deck.themes[slide.masterIndex] ?? deck.theme
    const allowedPalette =
      profile.brandPalette && profile.brandPalette.length > 0 ? profile.brandPalette : Object.values(theme.colors)
    const allowedFonts = (
      profile.allowedFonts && profile.allowedFonts.length > 0
        ? profile.allowedFonts
        : [theme.fonts.major, theme.fonts.minor]
    ).map((f) => f.toLowerCase())

    // 1. Bounds & Margin & Tiny shape & Background cover & Empty text & Unused placeholder
    for (const sh of slide.shapes) {
      const b = sh.bounds
      const hasGeom = b.width > 0 || b.height > 0

      // bounds
      const boundsSev = isEnabled('bounds')
      if (boundsSev && hasGeom) {
        const edges: string[] = []
        if (b.left < -1) edges.push(`left=${b.left}pt`)
        if (b.top < -1) edges.push(`top=${b.top}pt`)
        if (b.left + b.width > deck.slideWidth + 1) edges.push(`right=${Math.round(b.left + b.width)}pt`)
        if (b.top + b.height > deck.slideHeight + 1) edges.push(`bottom=${Math.round(b.top + b.height)}pt`)
        if (edges.length > 0) {
          findings.push({
            ruleId: 'bounds',
            severity: boundsSev,
            confidence: 'confirmed',
            slide: slide.slide,
            shapeIds: [sh.id],
            message: `Shape "${sh.name}" extends outside slide bounds (${edges.join(', ')})`,
            measured: edges.join(', '),
            threshold: `${deck.slideWidth}x${deck.slideHeight}pt`,
          })
        }
      }

      // background_cover
      const bgCoverSev = isEnabled('background_cover')
      const shArea = area(b)
      const isBackgroundCover =
        hasGeom &&
        sh.type !== 'picture' &&
        sh.fill.kind === 'solid' &&
        shArea / slideArea >= profile.backgroundCoverRatio &&
        !sh.text?.fullText.trim()
      if (bgCoverSev && isBackgroundCover && slide.layout !== 'Blank') {
        findings.push({
          ruleId: 'background_cover',
          severity: bgCoverSev,
          confidence: 'confirmed',
          slide: slide.slide,
          shapeIds: [sh.id],
          message: `Opaque shape "${sh.name}" covers ${Math.round((shArea / slideArea) * 100)}% of slide over layout "${slide.layout}"`,
          measured: Math.round((shArea / slideArea) * 100),
          threshold: Math.round(profile.backgroundCoverRatio * 100),
        })
      }

      // margin (skip intentional full-bleed backgrounds & decorative lines)
      const marginSev = isEnabled('margin')
      if (
        marginSev &&
        hasGeom &&
        sh.type !== 'line' &&
        !isBackgroundCover &&
        shArea / slideArea < 0.85 &&
        sh.text?.fullText.trim()
      ) {
        const minEdge = Math.min(
          b.left,
          b.top,
          deck.slideWidth - (b.left + b.width),
          deck.slideHeight - (b.top + b.height),
        )
        if (minEdge >= -1 && minEdge < profile.minMarginPt) {
          findings.push({
            ruleId: 'margin',
            severity: marginSev,
            confidence: 'confirmed',
            slide: slide.slide,
            shapeIds: [sh.id],
            message: `Content shape "${sh.name}" is ${Math.round(minEdge)}pt from slide edge (min ${profile.minMarginPt}pt)`,
            measured: Math.round(minEdge),
            threshold: profile.minMarginPt,
          })
        }
      }

      // tiny_shape
      const tinySev = isEnabled('tiny_shape')
      if (
        tinySev &&
        hasGeom &&
        sh.type !== 'line' &&
        b.width < profile.tinyShapeMaxPt &&
        b.height < profile.tinyShapeMaxPt
      ) {
        findings.push({
          ruleId: 'tiny_shape',
          severity: tinySev,
          confidence: 'confirmed',
          slide: slide.slide,
          shapeIds: [sh.id],
          message: `Shape "${sh.name}" is tiny (${b.width}x${b.height}pt < ${profile.tinyShapeMaxPt}pt)`,
          measured: `${b.width}x${b.height}pt`,
          threshold: profile.tinyShapeMaxPt,
        })
      }

      // empty_text & unused_placeholder
      if (sh.text !== undefined) {
        const trimmed = sh.text.fullText.trim()
        if (trimmed === '') {
          if (sh.placeholder) {
            const upSev = isEnabled('unused_placeholder')
            if (upSev) {
              findings.push({
                ruleId: 'unused_placeholder',
                severity: upSev,
                confidence: 'confirmed',
                slide: slide.slide,
                shapeIds: [sh.id],
                message: `Placeholder "${sh.name}" (${sh.placeholder.type}) is empty`,
              })
            }
          } else if (sh.type === 'textbox') {
            const etSev = isEnabled('empty_text')
            if (etSev) {
              findings.push({
                ruleId: 'empty_text',
                severity: etSev,
                confidence: 'confirmed',
                slide: slide.slide,
                shapeIds: [sh.id],
                message: `TextBox "${sh.name}" has empty text`,
              })
            }
          }
        } else if (DEFAULT_PLACEHOLDER_PATTERNS.some((re) => re.test(trimmed))) {
          const upSev = isEnabled('unused_placeholder')
          if (upSev) {
            findings.push({
              ruleId: 'unused_placeholder',
              severity: upSev,
              confidence: 'confirmed',
              slide: slide.slide,
              shapeIds: [sh.id],
              message: `Shape "${sh.name}" still contains default placeholder text "${trimmed.slice(0, 40)}"`,
            })
          }
        }
      }

      // Typography & Contrast & Palette on text runs
      if (sh.text && sh.text.fullText.trim().length > 0) {
        const bgRes = resolveEffectiveBackground(sh, slide)
        let reportedContrastUneval = false
        const reportedBadFonts = new Set<string>()
        let minFoundPt: number | null = null
        let worstContrast: { ratio: number; threshold: number; fg: string; bg: string } | null = null

        for (const para of sh.text.paragraphs) {
          for (const run of para.runs) {
            if (!run.text.trim()) continue

            if (run.fontSizePt !== undefined && run.fontSizePt < profile.minFontSizePt) {
              if (minFoundPt === null || run.fontSizePt < minFoundPt) minFoundPt = run.fontSizePt
            }

            if (run.fontFamily && !allowedFonts.includes(run.fontFamily.toLowerCase())) {
              reportedBadFonts.add(run.fontFamily)
            }

            const contrastSev = isEnabled('contrast')
            if (contrastSev) {
              if (bgRes.status === 'unresolved') {
                if (!reportedContrastUneval) {
                  reportedContrastUneval = true
                  findings.push({
                    ruleId: 'contrast',
                    severity: 'info',
                    confidence: 'unevaluated',
                    slide: slide.slide,
                    shapeIds: [sh.id],
                    message: `Contrast unevaluated for "${sh.name}": ${bgRes.reason}`,
                  })
                }
              } else if (run.color?.status === 'resolved') {
                const sz = run.fontSizePt ?? 16
                const isLarge = sz >= profile.largeTextPt || (Boolean(run.bold) && sz >= profile.largeBoldTextPt)
                const threshold = isLarge ? profile.contrastLargeRatio : profile.contrastBodyRatio
                const ratio = wcagContrastRatio(run.color.hex, bgRes.hex)
                if (ratio < threshold && (!worstContrast || ratio < worstContrast.ratio)) {
                  worstContrast = { ratio, threshold, fg: run.color.hex, bg: bgRes.hex }
                }
              }
            }
          }
        }

        const floorSev = isEnabled('typography_floor')
        if (floorSev && minFoundPt !== null) {
          findings.push({
            ruleId: 'typography_floor',
            severity: floorSev,
            confidence: 'confirmed',
            slide: slide.slide,
            shapeIds: [sh.id],
            message: `Text in "${sh.name}" uses ${minFoundPt}pt (minimum ${profile.minFontSizePt}pt)`,
            measured: minFoundPt,
            threshold: profile.minFontSizePt,
          })
        }

        const fontSev = isEnabled('typography_font')
        if (fontSev && reportedBadFonts.size > 0) {
          findings.push({
            ruleId: 'typography_font',
            severity: fontSev,
            confidence: 'confirmed',
            slide: slide.slide,
            shapeIds: [sh.id],
            message: `Font(s) [${[...reportedBadFonts].join(', ')}] in "${sh.name}" outside theme/brand whitelist`,
            measured: [...reportedBadFonts].join(', '),
            threshold: allowedFonts.join(', '),
          })
        }

        const contrastSev = isEnabled('contrast')
        if (contrastSev && worstContrast) {
          findings.push({
            ruleId: 'contrast',
            severity: contrastSev,
            confidence: 'confirmed',
            slide: slide.slide,
            shapeIds: [sh.id],
            message: `Low contrast in "${sh.name}": ${worstContrast.ratio}:1 (${worstContrast.fg} on ${worstContrast.bg}, min ${worstContrast.threshold}:1)`,
            measured: worstContrast.ratio,
            threshold: worstContrast.threshold,
          })
        }

        // text_overflow (suspected heuristic)
        const overflowSev = isEnabled('text_overflow')
        if (overflowSev && hasGeom && sh.text.autoFit !== 'shape') {
          const est = estimateTextHeightPt(sh)
          if (est && est.estimated / est.available > profile.overflowRatioThreshold) {
            findings.push({
              ruleId: 'text_overflow',
              severity: overflowSev,
              confidence: 'suspected',
              slide: slide.slide,
              shapeIds: [sh.id],
              message: `Text in "${sh.name}" may overflow box (est ${est.estimated}pt > ${est.available}pt available)`,
              measured: est.estimated,
              threshold: est.available,
            })
          }
        }
      }

      // palette conformance (solid fill)
      const paletteSev = isEnabled('palette')
      if (paletteSev && sh.fill.kind === 'solid' && sh.fill.color.status === 'resolved' && allowedPalette.length > 0) {
        const hex = sh.fill.color.hex
        const minDist = Math.min(...allowedPalette.map((p) => colorDistanceRgb(hex, p)))
        if (minDist > profile.paletteToleranceRgb) {
          findings.push({
            ruleId: 'palette',
            severity: paletteSev,
            confidence: 'confirmed',
            slide: slide.slide,
            shapeIds: [sh.id],
            message: `Fill color ${hex} on "${sh.name}" is outside palette (nearest RGB distance ${Math.round(minDist)} > ${profile.paletteToleranceRgb})`,
            measured: Math.round(minDist),
            threshold: profile.paletteToleranceRgb,
          })
        }
      }

      // chart_structure
      const chartSev = isEnabled('chart_structure')
      if (chartSev && sh.chart) {
        if (sh.chart.parseError) {
          findings.push({
            ruleId: 'chart_structure',
            severity: chartSev,
            confidence: 'confirmed',
            slide: slide.slide,
            shapeIds: [sh.id],
            message: `Chart "${sh.name}" XML failed to parse: ${sh.chart.parseError}`,
          })
        } else {
          for (const ser of sh.chart.series) {
            if (sh.chart.categories.length > 0 && ser.values.length !== sh.chart.categories.length) {
              findings.push({
                ruleId: 'chart_structure',
                severity: chartSev,
                confidence: 'confirmed',
                slide: slide.slide,
                shapeIds: [sh.id],
                message: `Chart "${sh.name}" series "${ser.name}" has ${ser.values.length} values vs ${sh.chart.categories.length} categories`,
                measured: ser.values.length,
                threshold: sh.chart.categories.length,
              })
            }
            if (ser.values.some((v) => v === null || !Number.isFinite(v))) {
              findings.push({
                ruleId: 'chart_structure',
                severity: chartSev,
                confidence: 'confirmed',
                slide: slide.slide,
                shapeIds: [sh.id],
                message: `Chart "${sh.name}" series "${ser.name}" contains non-finite values`,
              })
            }
          }
        }
      }
    }

    // 2. Container-aware pairwise overlap
    const overlapSev = isEnabled('overlap')
    if (overlapSev) {
      const geomShapes = slide.shapes.filter((s) => area(s.bounds) > 0 && s.type !== 'line')
      for (let i = 0; i < geomShapes.length; i++) {
        for (let j = i + 1; j < geomShapes.length; j++) {
          const a = geomShapes[i]!
          const b = geomShapes[j]!
          const ov = intersectionArea(a.bounds, b.bounds)
          if (ov <= 1) continue

          const areaA = area(a.bounds)
          const areaB = area(b.bounds)
          const smaller = Math.min(areaA, areaB)
          const containment = ov / smaller

          // Intentional containment: smaller shape sits inside a larger background/card container
          const larger = areaA >= areaB ? a : b
          const inner = areaA >= areaB ? b : a
          const largerIsContainer =
            larger.zOrder < inner.zOrder && (!larger.text?.fullText.trim() || area(larger.bounds) / slideArea >= 0.85)
          if (containment >= profile.containmentOverlapThreshold && largerIsContainer) {
            continue
          }

          const rotated = Math.abs(a.rotationDeg) > 1 || Math.abs(b.rotationDeg) > 1
          findings.push({
            ruleId: 'overlap',
            severity: overlapSev,
            confidence: rotated ? 'suspected' : 'confirmed',
            slide: slide.slide,
            shapeIds: [a.id, b.id],
            message: `"${a.name}" and "${b.name}" overlap (${Math.round(ov)} sq pt)${rotated ? ' [rotated AABB]' : ''}`,
            measured: Math.round(ov),
          })
        }
      }
    }

    // 3. Peer alignment drift (near-aligned shapes off by alignmentMinDriftPt..alignmentMaxDriftPt)
    const alignSev = isEnabled('alignment')
    if (alignSev) {
      const peers = slide.shapes.filter(
        (s) => area(s.bounds) > 0 && s.type !== 'line' && area(s.bounds) / slideArea < 0.8,
      )
      const reportedPairs = new Set<string>()
      for (let i = 0; i < peers.length; i++) {
        for (let j = i + 1; j < peers.length; j++) {
          const a = peers[i]!
          const b = peers[j]!
          const pairKey = `${a.id}:${b.id}`
          if (reportedPairs.has(pairKey)) continue

          const dLeft = Math.abs(a.bounds.left - b.bounds.left)
          const dTop = Math.abs(a.bounds.top - b.bounds.top)
          const drift =
            dLeft >= profile.alignmentMinDriftPt && dLeft <= profile.alignmentMaxDriftPt
              ? { axis: 'left', value: dLeft }
              : dTop >= profile.alignmentMinDriftPt && dTop <= profile.alignmentMaxDriftPt
                ? { axis: 'top', value: dTop }
                : null
          if (drift) {
            reportedPairs.add(pairKey)
            findings.push({
              ruleId: 'alignment',
              severity: alignSev,
              confidence: 'confirmed',
              slide: slide.slide,
              shapeIds: [a.id, b.id],
              message: `"${a.name}" and "${b.name}" are near-aligned on ${drift.axis} (off by ${Math.round(drift.value * 10) / 10}pt)`,
              measured: Math.round(drift.value * 10) / 10,
              threshold: profile.alignmentMinDriftPt,
            })
          }
        }
      }
    }
  }

  let errors = 0
  let warnings = 0
  let info = 0
  let unevaluated = 0
  for (const f of findings) {
    if (f.confidence === 'unevaluated') unevaluated++
    if (f.severity === 'error') errors++
    else if (f.severity === 'warn') warnings++
    else info++
  }

  return {
    revision: deck.revision,
    profile: profile.name,
    passed: errors === 0,
    summary: {
      slidesChecked: targetSlides.length,
      errors,
      warnings,
      info,
      unevaluated,
    },
    findings,
  }
}

// ---------------------------------------------------------------------------
// Tier-2 Closed-Loop Visual Review Rubric & Cross-Family Verdict Gate
// ---------------------------------------------------------------------------

export interface RubricCriterion {
  id: string
  dimension: 'design' | 'content' | 'coherence'
  critical: boolean
  question: string
}

export const DEFAULT_VISUAL_RUBRIC: RubricCriterion[] = [
  {
    id: 'design_hierarchy',
    dimension: 'design',
    critical: true,
    question: 'Is there a clear visual hierarchy (title, supporting points, focal visual) readable at a glance?',
  },
  {
    id: 'design_whitespace',
    dimension: 'design',
    critical: false,
    question: 'Is whitespace balanced without cramped edges, collisions, or awkward empty voids?',
  },
  {
    id: 'design_legibility',
    dimension: 'design',
    critical: true,
    question: 'Is every text label, chart axis, and card legible without clipping, truncation, or low contrast?',
  },
  {
    id: 'content_clarity',
    dimension: 'content',
    critical: true,
    question: 'Does the slide communicate a clear, concrete message rather than generic filler?',
  },
  {
    id: 'content_conciseness',
    dimension: 'content',
    critical: false,
    question: 'Is text density concise and scannable rather than a wall of prose?',
  },
  {
    id: 'coherence_style',
    dimension: 'coherence',
    critical: false,
    question: 'Are palette, typography, and layout alignment consistent with the rest of the deck?',
  },
]

export const ModelFamilySchema = z.enum(['claude', 'gemini', 'openai', 'other'])
export type ModelFamily = z.infer<typeof ModelFamilySchema>

export const VisualVerdictInputSchema = z.object({
  deckRevision: z.string().min(1),
  authorModelFamily: ModelFamilySchema,
  reviewerModelFamily: ModelFamilySchema,
  allowSameFamilyWaiver: z.boolean().default(false),
  criteria: z
    .array(
      z.object({
        id: z.string().min(1),
        passed: z.boolean(),
        evidence: z.string().min(1),
        shapeIds: z.array(z.string()).optional(),
      }),
    )
    .min(1),
})
export type VisualVerdictInput = z.infer<typeof VisualVerdictInputSchema>

export interface CombinedGateResult {
  gateStatus: 'PASS' | 'FAIL'
  deckRevision: string
  tier1Passed: boolean
  tier2Passed: boolean
  score: number
  passThreshold: number
  authorModelFamily: ModelFamily
  reviewerModelFamily: ModelFamily
  failedCriteria: Array<{ id: string; critical: boolean; evidence: string; shapeIds?: string[] }>
  recordedAt: string
}

export function inferModelFamily(clientName?: string): ModelFamily {
  const s = (clientName ?? '').toLowerCase()
  if (s.includes('claude') || s.includes('anthropic')) return 'claude'
  if (s.includes('codex') || s.includes('openai') || s.includes('gpt')) return 'openai'
  if (s.includes('gemini') || s.includes('antigravity') || s.includes('agy')) return 'gemini'
  return 'other'
}

export function recommendedReviewerFamilies(author: ModelFamily): ModelFamily[] {
  const all: ModelFamily[] = ['claude', 'openai', 'gemini']
  return all.filter((f) => f !== author)
}

export class VerdictStore {
  private verdicts = new Map<string, CombinedGateResult>()

  evaluateAndRecord(
    deckKey: string,
    currentRevision: string,
    tier1Report: QualityReport,
    input: VisualVerdictInput,
    passThreshold = 0.85,
  ): CombinedGateResult {
    const parsed = VisualVerdictInputSchema.parse(input)

    if (parsed.deckRevision !== currentRevision) {
      throw new Error(
        `STALE_REVISION: Visual verdict is for revision "${parsed.deckRevision}", but current deck revision is "${currentRevision}". Re-render and re-review.`,
      )
    }

    if (
      parsed.authorModelFamily === parsed.reviewerModelFamily &&
      parsed.authorModelFamily !== 'other' &&
      !parsed.allowSameFamilyWaiver
    ) {
      throw new Error(
        `SAME_FAMILY_REVIEW_REJECTED: Author and reviewer are both "${parsed.authorModelFamily}". Visual review requires a different model family (or explicit allowSameFamilyWaiver: true).`,
      )
    }

    const rubricById = new Map(DEFAULT_VISUAL_RUBRIC.map((c) => [c.id, c]))
    const providedById = new Map(parsed.criteria.map((c) => [c.id, c]))
    for (const req of DEFAULT_VISUAL_RUBRIC) {
      if (!providedById.has(req.id)) {
        throw new Error(`INCOMPLETE_RUBRIC: Missing required rubric criterion "${req.id}"`)
      }
    }

    let passedCount = 0
    let criticalFail = false
    const failedCriteria: CombinedGateResult['failedCriteria'] = []

    for (const item of parsed.criteria) {
      const def = rubricById.get(item.id)
      if (item.passed) {
        passedCount++
      } else {
        const critical = def?.critical ?? false
        if (critical) criticalFail = true
        failedCriteria.push({
          id: item.id,
          critical,
          evidence: item.evidence,
          ...(item.shapeIds ? { shapeIds: item.shapeIds } : {}),
        })
      }
    }

    const score = Math.round((passedCount / parsed.criteria.length) * 1000) / 1000
    const tier2Passed = !criticalFail && score >= passThreshold
    const tier1Passed = tier1Report.passed
    const result: CombinedGateResult = {
      gateStatus: tier1Passed && tier2Passed ? 'PASS' : 'FAIL',
      deckRevision: currentRevision,
      tier1Passed,
      tier2Passed,
      score,
      passThreshold,
      authorModelFamily: parsed.authorModelFamily,
      reviewerModelFamily: parsed.reviewerModelFamily,
      failedCriteria,
      recordedAt: new Date().toISOString(),
    }

    this.verdicts.set(deckKey, result)
    return result
  }

  getValidVerdict(deckKey: string, currentRevision: string): CombinedGateResult | null {
    const existing = this.verdicts.get(deckKey)
    if (!existing) return null
    if (existing.deckRevision !== currentRevision) {
      this.verdicts.delete(deckKey)
      return null
    }
    return existing
  }

  invalidate(deckKey: string): void {
    this.verdicts.delete(deckKey)
  }
}
