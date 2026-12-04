import { createHash, randomUUID } from 'node:crypto'
import { z } from 'zod'
import {
  alphaCompositeHex,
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
  profileFingerprint: string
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

function canonicalizeValue(value: unknown): unknown {
  if (Array.isArray(value)) {
    return value.map(canonicalizeValue)
  }
  if (value !== null && typeof value === 'object') {
    const out: Record<string, unknown> = {}
    for (const key of Object.keys(value as Record<string, unknown>).sort()) {
      const v = (value as Record<string, unknown>)[key]
      if (v !== undefined) {
        out[key] = canonicalizeValue(v)
      }
    }
    return out
  }
  return value
}

/**
 * Deterministic SHA-256 fingerprint of a resolved `QualityProfile`, binding every
 * numeric threshold, palette/font rule, and per-rule severity override so visual
 * review bundles cannot be satisfied under weaker Tier-1 requirements.
 */
export function computeProfileFingerprint(profile: QualityProfile): string {
  const canonical = JSON.stringify(canonicalizeValue(profile))
  return createHash('sha256').update(canonical).digest('hex')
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

export function effectiveBounds(sh: ShapeModel): Bounds {
  const b = sh.bounds
  const rot = sh.rotationDeg ?? 0
  if (Math.abs(rot % 360) < 0.01) return b
  const rad = (rot * Math.PI) / 180
  const cos = Math.abs(Math.cos(rad))
  const sin = Math.abs(Math.sin(rad))
  const cx = b.left + b.width / 2
  const cy = b.top + b.height / 2
  const w = b.width * cos + b.height * sin
  const h = b.width * sin + b.height * cos
  return {
    left: Math.round((cx - w / 2) * 100) / 100,
    top: Math.round((cy - h / 2) * 100) / 100,
    width: Math.round(w * 100) / 100,
    height: Math.round(h * 100) / 100,
  }
}

function extractSolidColor(fill: ResolvedFill): { hex: string; alpha: number } | null {
  if (fill.kind === 'solid' && fill.color.status === 'resolved') {
    return { hex: fill.color.hex, alpha: fill.color.alpha ?? 1 }
  }
  return null
}

/**
 * Determine the effective solid background color behind a shape by compositing
 * from slide background upward through covering containers and the shape's own fill.
 * Returns `unresolved` whenever any contributing layer is non-solid, unresolved,
 * or only partially overlaps the text shape.
 */
function resolveEffectiveBackground(
  shape: ShapeModel,
  slide: SlideModel,
): { status: 'resolved'; hex: string } | { status: 'unresolved'; reason: string } {
  const sBounds = effectiveBounds(shape)
  const sArea = area(sBounds)

  // Start with slide background
  const slideSolid = extractSolidColor(slide.background)
  let baseHex: string | null = slideSolid && slideSolid.alpha >= 0.999 ? slideSolid.hex : null
  let baseUnresolvedReason =
    slide.background.kind === 'solid'
      ? slide.background.color.status === 'unresolved'
        ? `Slide background unresolved (${slide.background.color.reason})`
        : 'Slide background is semi-transparent'
      : `Slide background is ${slide.background.kind}`

  // Composite covering shapes behind `shape` in ascending zOrder
  if (sArea > 0) {
    const behind = slide.shapes
      .filter((other) => other.id !== shape.id && other.zOrder < shape.zOrder && other.boundsResolved !== false)
      .sort((a, b) => a.zOrder - b.zOrder)

    for (const bgShape of behind) {
      if (bgShape.fill.kind === 'none') continue
      const bgBounds = effectiveBounds(bgShape)
      const ov = intersectionArea(sBounds, bgBounds)
      if (ov <= 0) continue

      if (bgShape.fill.kind === 'inherited') {
        baseHex = null
        baseUnresolvedReason = `Underlying shape "${bgShape.name}" has inherited/unknown fill`
        continue
      }

      const fullyCovers =
        bgBounds.left <= sBounds.left &&
        bgBounds.top <= sBounds.top &&
        bgBounds.left + bgBounds.width >= sBounds.left + sBounds.width &&
        bgBounds.top + bgBounds.height >= sBounds.top + sBounds.height

      if (!fullyCovers) {
        // Shape spans across the edge of a colored shape behind it — background is non-uniform
        const ratio = ov / sArea
        baseHex = null
        baseUnresolvedReason = `Underlying shape "${bgShape.name}" partially overlaps text (${Math.round(ratio * 100)}%)`
        continue
      }

      const bgSolid = extractSolidColor(bgShape.fill)
      if (bgSolid) {
        if (bgSolid.alpha >= 0.999) {
          baseHex = bgSolid.hex
        } else if (baseHex) {
          baseHex = alphaCompositeHex(bgSolid.hex, bgSolid.alpha, baseHex)
        } else {
          baseHex = null
          baseUnresolvedReason = `Semi-transparent container "${bgShape.name}" over non-solid background`
        }
      } else {
        baseHex = null
        baseUnresolvedReason = `Underlying container "${bgShape.name}" has ${bgShape.fill.kind} fill`
      }
    }
  }

  // Apply shape's own fill
  if (shape.fill.kind === 'none' || shape.fill.kind === 'inherited') {
    if (baseHex) return { status: 'resolved', hex: baseHex }
    return { status: 'unresolved', reason: baseUnresolvedReason }
  }
  const own = extractSolidColor(shape.fill)
  if (own) {
    if (own.alpha >= 0.999) return { status: 'resolved', hex: own.hex }
    if (baseHex) return { status: 'resolved', hex: alphaCompositeHex(own.hex, own.alpha, baseHex) }
    return { status: 'unresolved', reason: `Shape fill is semi-transparent over ${baseUnresolvedReason}` }
  }
  if (shape.fill.kind === 'solid' && shape.fill.color.status === 'unresolved') {
    return { status: 'unresolved', reason: `Shape fill color unresolved (${shape.fill.color.reason})` }
  }
  return { status: 'unresolved', reason: `Shape fill is ${shape.fill.kind}` }
}

function estimateTextHeightPt(shape: ShapeModel): { estimated: number; available: number } | null {
  if (!shape.text) return null
  const text = shape.text.fullText.trim()
  if (!text) return null
  const m = shape.text.marginsPt ?? { left: 7.2, right: 7.2, top: 3.6, bottom: 3.6 }
  const availW = Math.max(1, shape.bounds.width - m.left - m.right)
  const availH = Math.max(1, shape.bounds.height - m.top - m.bottom)
  const wrapEnabled = shape.text.wrap !== false

  let totalH = 0
  for (const para of shape.text.paragraphs) {
    const sizedRuns = para.runs.map((r) => r.fontSizePt).filter((s): s is number => s !== undefined && s > 0)
    const maxFont = sizedRuns.length > 0 ? Math.max(...sizedRuns) : 14
    const lineHeight = maxFont * 1.25
    const avgCharWidth = maxFont * 0.52
    const charsPerLine = Math.max(1, Math.floor(availW / avgCharWidth))
    const segments = para.text.split('\n')
    for (const seg of segments) {
      const lines = wrapEnabled ? Math.max(1, Math.ceil(seg.length / charsPerLine)) : 1
      totalH += lines * lineHeight
    }
  }
  return { estimated: Math.round(totalH * 10) / 10, available: Math.round(availH * 10) / 10 }
}

function isBlankLayout(slide: SlideModel): boolean {
  if (slide.layoutType) return slide.layoutType.toLowerCase() === 'blank'
  return slide.layout.trim().toLowerCase() === 'blank'
}

function isContainedPair(a: ShapeModel, b: ShapeModel, threshold: number): boolean {
  const ba = effectiveBounds(a)
  const bb = effectiveBounds(b)
  const areaA = area(ba)
  const areaB = area(bb)
  const smaller = Math.min(areaA, areaB)
  if (smaller <= 0) return false
  const ov = intersectionArea(ba, bb)
  if (ov / smaller < threshold) return false
  const larger = areaA >= areaB ? a : b
  const inner = areaA >= areaB ? b : a
  return larger.zOrder < inner.zOrder && !larger.text?.fullText.trim()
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
  const ruleSet = options?.rules ? new Set(options.rules) : null
  const findings: QualityFinding[] = []

  const isEnabled = (ruleId: QualityRuleId): Exclude<RuleSeverity, 'off'> | null => {
    if (ruleSet && !ruleSet.has(ruleId)) return null
    return effectiveSeverity(ruleId, profile)
  }

  let targetSlides: SlideModel[]
  if (options?.slides !== undefined) {
    if (options.slides.length === 0) {
      throw new Error('INVALID_SLIDE_SELECTION: slides selection must not be empty')
    }
    const existingNums = new Set(deck.slides.map((s) => s.slide))
    const missing = options.slides.filter((n) => !existingNums.has(n))
    if (missing.length > 0) {
      throw new Error(
        `INVALID_SLIDE_SELECTION: slide(s) [${missing.join(', ')}] do not exist (deck has ${deck.slides.length} slide(s))`,
      )
    }
    const slideSet = new Set(options.slides)
    targetSlides = deck.slides.filter((s) => slideSet.has(s.slide))
  } else {
    targetSlides = deck.slides
  }

  const slideCanvas: Bounds = { left: 0, top: 0, width: deck.slideWidth, height: deck.slideHeight }
  const slideArea = deck.slideWidth * deck.slideHeight

  for (const slide of targetSlides) {
    const theme = deck.themes[slide.masterIndex] ?? deck.theme
    const themeKnown = deck.themeResolved !== false
    const hasExplicitBrandPalette = Boolean(profile.brandPalette && profile.brandPalette.length > 0)
    const hasExplicitAllowedFonts = Boolean(profile.allowedFonts && profile.allowedFonts.length > 0)
    const allowedPalette = hasExplicitBrandPalette
      ? profile.brandPalette!
      : themeKnown
        ? Object.values(theme.colors)
        : []
    const allowedFonts = (
      hasExplicitAllowedFonts ? profile.allowedFonts! : themeKnown ? [theme.fonts.major, theme.fonts.minor] : []
    ).map((f) => f.toLowerCase())

    if (!themeKnown && !hasExplicitBrandPalette && isEnabled('palette')) {
      findings.push({
        ruleId: 'palette',
        severity: 'info',
        confidence: 'unevaluated',
        slide: slide.slide,
        shapeIds: [],
        message: 'Slide palette conformance unevaluated because live host did not expose presentation theme colors.',
      })
    }
    if (!themeKnown && !hasExplicitAllowedFonts && isEnabled('typography_font')) {
      findings.push({
        ruleId: 'typography_font',
        severity: 'info',
        confidence: 'unevaluated',
        slide: slide.slide,
        shapeIds: [],
        message: 'Slide font conformance unevaluated because live host did not expose presentation theme fonts.',
      })
    }

    const checkPaletteColor = (hex: string, shapeId: string | null, label: string): void => {
      const paletteSev = isEnabled('palette')
      if (!paletteSev || allowedPalette.length === 0) return
      const minDist = Math.min(...allowedPalette.map((p) => colorDistanceRgb(hex, p)))
      if (minDist > profile.paletteToleranceRgb) {
        findings.push({
          ruleId: 'palette',
          severity: paletteSev,
          confidence: 'confirmed',
          slide: slide.slide,
          shapeIds: shapeId ? [shapeId] : [],
          message: `${label} color ${hex} is outside palette (nearest RGB distance ${Math.round(minDist)} > ${profile.paletteToleranceRgb})`,
          measured: Math.round(minDist),
          threshold: profile.paletteToleranceRgb,
        })
      }
    }

    // Slide background palette conformance
    if (slide.background.kind === 'solid' && slide.background.color.status === 'resolved') {
      checkPaletteColor(slide.background.color.hex, null, `Slide ${slide.slide} background`)
    }

    const canvasKnown = deck.canvasDimensionsResolved !== false
    if (!canvasKnown) {
      findings.push({
        ruleId: 'bounds',
        severity: 'info',
        confidence: 'unevaluated',
        slide: slide.slide,
        shapeIds: [],
        message: `Slide canvas dimensions (${deck.slideWidth}x${deck.slideHeight}pt) could not be resolved from the live host; bounds and margin findings are downgraded to suspected.`,
      })
    }

    // 1. Per-shape checks
    for (const sh of slide.shapes) {
      const geomKnown = sh.boundsResolved !== false
      const rotKnown = sh.rotationResolved !== false
      const b = effectiveBounds(sh)
      const hasGeom = geomKnown && (b.width > 0 || b.height > 0)
      const coveredCanvasArea = geomKnown ? intersectionArea(b, slideCanvas) : 0
      const coveredRatio = slideArea > 0 ? coveredCanvasArea / slideArea : 0

      // bounds (using rotated AABB)
      const boundsSev = isEnabled('bounds')
      if (boundsSev && hasGeom) {
        const edges: string[] = []
        if (b.left < -1) edges.push(`left=${b.left}pt`)
        if (b.top < -1) edges.push(`top=${b.top}pt`)
        if (b.left + b.width > deck.slideWidth + 1) edges.push(`right=${Math.round(b.left + b.width)}pt`)
        if (b.top + b.height > deck.slideHeight + 1) edges.push(`bottom=${Math.round(b.top + b.height)}pt`)
        if (edges.length > 0) {
          const onlyTopLeft = edges.every((e) => e.startsWith('left=') || e.startsWith('top='))
          const boundsConf: FindingConfidence = rotKnown && (canvasKnown || onlyTopLeft) ? 'confirmed' : 'suspected'
          findings.push({
            ruleId: 'bounds',
            severity: boundsSev,
            confidence: boundsConf,
            slide: slide.slide,
            shapeIds: [sh.id],
            message: `Shape "${sh.name}" extends outside slide bounds (${edges.join(', ')})`,
            measured: edges.join(', '),
            threshold: `${deck.slideWidth}x${deck.slideHeight}pt`,
          })
        }
      }

      // background_cover (actual intersected canvas coverage + strict opacity check)
      const bgCoverSev = isEnabled('background_cover')
      const solidFill = extractSolidColor(sh.fill)
      const isOpaqueSolidCover = Boolean(solidFill && solidFill.alpha >= 0.999)
      const isSemiOpaqueSolidCover = Boolean(solidFill && solidFill.alpha >= 0.5 && solidFill.alpha < 0.999)
      const isPotentialCover =
        hasGeom &&
        coveredRatio >= profile.backgroundCoverRatio &&
        (isOpaqueSolidCover || isSemiOpaqueSolidCover || sh.fill.kind === 'picture' || sh.fill.kind === 'gradient')
      if (bgCoverSev && isPotentialCover && !isBlankLayout(slide)) {
        const confirmed = canvasKnown && rotKnown && isOpaqueSolidCover && Math.abs(sh.rotationDeg % 90) < 0.5
        findings.push({
          ruleId: 'background_cover',
          severity: bgCoverSev,
          confidence: confirmed ? 'confirmed' : 'suspected',
          slide: slide.slide,
          shapeIds: [sh.id],
          message: `Shape "${sh.name}" covers ${Math.round(coveredRatio * 100)}% of slide over non-blank layout "${slide.layout}"`,
          measured: Math.round(coveredRatio * 100),
          threshold: Math.round(profile.backgroundCoverRatio * 100),
        })
      }

      // margin (text shapes, charts, tables, and content pictures; skip full-bleed backgrounds & lines)
      const marginSev = isEnabled('margin')
      const isContentShape =
        Boolean(sh.text?.fullText.trim()) || sh.type === 'chart' || sh.type === 'table' || sh.type === 'picture'
      if (marginSev && hasGeom && sh.type !== 'line' && !isPotentialCover && coveredRatio < 0.85 && isContentShape) {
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
            confidence: canvasKnown && rotKnown ? 'confirmed' : 'suspected',
            slide: slide.slide,
            shapeIds: [sh.id],
            message: `Content shape "${sh.name}" is ${Math.round(minEdge)}pt from slide edge (min ${profile.minMarginPt}pt)`,
            measured: Math.round(minEdge),
            threshold: profile.minMarginPt,
          })
        }
      }

      // tiny_shape (only skip when geometry is unresolved; truly 0x0 resolved shapes are flagged!)
      const tinySev = isEnabled('tiny_shape')
      if (
        tinySev &&
        geomKnown &&
        sh.type !== 'line' &&
        sh.bounds.width < profile.tinyShapeMaxPt &&
        sh.bounds.height < profile.tinyShapeMaxPt
      ) {
        findings.push({
          ruleId: 'tiny_shape',
          severity: tinySev,
          confidence: 'confirmed',
          slide: slide.slide,
          shapeIds: [sh.id],
          message: `Shape "${sh.name}" is tiny (${sh.bounds.width}x${sh.bounds.height}pt < ${profile.tinyShapeMaxPt}pt)`,
          measured: `${sh.bounds.width}x${sh.bounds.height}pt`,
          threshold: profile.tinyShapeMaxPt,
        })
      }

      // empty_text & unused_placeholder
      if (sh.text === undefined) {
        if (sh.type === 'textbox') {
          const etSev = isEnabled('empty_text')
          if (etSev) {
            findings.push({
              ruleId: 'empty_text',
              severity: etSev,
              confidence: 'confirmed',
              slide: slide.slide,
              shapeIds: [sh.id],
              message: `TextBox "${sh.name}" has no text body`,
            })
          }
        }
      } else {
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
              confidence: sh.placeholder ? 'confirmed' : 'suspected',
              slide: slide.slide,
              shapeIds: [sh.id],
              message: `Shape "${sh.name}" still contains default placeholder text "${trimmed.slice(0, 40)}"`,
            })
          }
        }
      }

      // Typography & Contrast & Text Palette
      if (sh.text && sh.text.fullText.trim().length > 0) {
        const bgRes = resolveEffectiveBackground(sh, slide)
        let reportedContrastUneval = false
        let reportedFloorUneval = false
        const reportedBadFonts = new Set<string>()
        const reportedBadTextColors = new Set<string>()
        let minFoundPt: number | null = null
        let worstContrast: { ratio: number; threshold: number; fg: string; bg: string } | null = null

        for (const para of sh.text.paragraphs) {
          for (const run of para.runs) {
            if (!run.text.trim()) continue

            if (run.fontSizePt === undefined) {
              if (!reportedFloorUneval && isEnabled('typography_floor')) {
                reportedFloorUneval = true
                findings.push({
                  ruleId: 'typography_floor',
                  severity: 'info',
                  confidence: 'unevaluated',
                  slide: slide.slide,
                  shapeIds: [sh.id],
                  message: `Font size unevaluated for "${sh.name}": font size not resolved from run or inheritance chain`,
                })
              }
            } else if (run.fontSizePt < profile.minFontSizePt) {
              if (minFoundPt === null || run.fontSizePt < minFoundPt) minFoundPt = run.fontSizePt
            }

            if (run.fontFamily && !allowedFonts.includes(run.fontFamily.toLowerCase())) {
              reportedBadFonts.add(run.fontFamily)
            }

            if (run.color?.status === 'resolved') {
              reportedBadTextColors.add(run.color.hex)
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
              } else if (!run.color || run.color.status !== 'resolved') {
                if (!reportedContrastUneval) {
                  reportedContrastUneval = true
                  findings.push({
                    ruleId: 'contrast',
                    severity: 'info',
                    confidence: 'unevaluated',
                    slide: slide.slide,
                    shapeIds: [sh.id],
                    message: `Contrast unevaluated for "${sh.name}": ${run.color?.reason ?? 'text foreground color unresolved'}`,
                  })
                }
              } else {
                const fgAlpha = run.color.alpha ?? 1
                const effectiveFg =
                  fgAlpha < 0.999 ? alphaCompositeHex(run.color.hex, fgAlpha, bgRes.hex) : run.color.hex
                const sz = run.fontSizePt ?? 14
                const isLarge = sz >= profile.largeTextPt || (Boolean(run.bold) && sz >= profile.largeBoldTextPt)
                const threshold = isLarge ? profile.contrastLargeRatio : profile.contrastBodyRatio
                const ratio = wcagContrastRatio(effectiveFg, bgRes.hex)
                if (ratio < threshold && (!worstContrast || ratio < worstContrast.ratio)) {
                  worstContrast = { ratio, threshold, fg: effectiveFg, bg: bgRes.hex }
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

        for (const textHex of reportedBadTextColors) {
          checkPaletteColor(textHex, sh.id, `Text color on "${sh.name}"`)
        }

        const contrastSev = isEnabled('contrast')
        if (contrastSev && worstContrast) {
          const roundedRatio = Math.round(worstContrast.ratio * 100) / 100
          findings.push({
            ruleId: 'contrast',
            severity: contrastSev,
            confidence: 'confirmed',
            slide: slide.slide,
            shapeIds: [sh.id],
            message: `Low contrast in "${sh.name}": ${roundedRatio}:1 (${worstContrast.fg} on ${worstContrast.bg}, min ${worstContrast.threshold}:1)`,
            measured: roundedRatio,
            threshold: worstContrast.threshold,
          })
        }

        // text_overflow (suspected heuristic; skip when autofit shrinks or resizes box)
        const overflowSev = isEnabled('text_overflow')
        if (overflowSev && hasGeom && sh.text.autoFit !== 'shape' && sh.text.autoFit !== 'normal') {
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

      // palette conformance (solid shape fill + line color; pictures/charts exempt)
      if (sh.type !== 'picture' && sh.type !== 'chart') {
        if (sh.fill.kind === 'solid' && sh.fill.color.status === 'resolved') {
          checkPaletteColor(sh.fill.color.hex, sh.id, `Fill on "${sh.name}"`)
        }
        if (sh.line?.color?.status === 'resolved') {
          checkPaletteColor(sh.line.color.hex, sh.id, `Line on "${sh.name}"`)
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
        } else if (sh.chart.supported === false) {
          findings.push({
            ruleId: 'chart_structure',
            severity: 'info',
            confidence: 'unevaluated',
            slide: slide.slide,
            shapeIds: [sh.id],
            message: `Chart "${sh.name}" unevaluated: ${sh.chart.unsupportedReason ?? `unsupported type ${sh.chart.chartType}`}`,
          })
        } else if (sh.chart.chartType === 'scatterChart') {
          for (const ser of sh.chart.series) {
            const xVals = ser.xValues ?? []
            if (xVals.length !== ser.values.length) {
              findings.push({
                ruleId: 'chart_structure',
                severity: chartSev,
                confidence: 'confirmed',
                slide: slide.slide,
                shapeIds: [sh.id],
                message: `Scatter chart "${sh.name}" series "${ser.name}" has ${xVals.length} X values vs ${ser.values.length} Y values`,
                measured: xVals.length,
                threshold: ser.values.length,
              })
            }
            if (
              xVals.some((v) => v === null || !Number.isFinite(v)) ||
              ser.values.some((v) => v === null || !Number.isFinite(v))
            ) {
              findings.push({
                ruleId: 'chart_structure',
                severity: chartSev,
                confidence: 'confirmed',
                slide: slide.slide,
                shapeIds: [sh.id],
                message: `Scatter chart "${sh.name}" series "${ser.name}" contains missing or non-finite X/Y values`,
              })
            }
          }
        } else {
          for (const ser of sh.chart.series) {
            const serCats = ser.categories ?? sh.chart.categories
            if (serCats.length > 0 && ser.values.length !== serCats.length) {
              findings.push({
                ruleId: 'chart_structure',
                severity: chartSev,
                confidence: 'confirmed',
                slide: slide.slide,
                shapeIds: [sh.id],
                message: `Chart "${sh.name}" series "${ser.name}" has ${ser.values.length} values vs ${serCats.length} categories`,
                measured: ser.values.length,
                threshold: serCats.length,
              })
            }
            if (ser.values.some((v) => v === null || !Number.isFinite(v))) {
              findings.push({
                ruleId: 'chart_structure',
                severity: chartSev,
                confidence: 'confirmed',
                slide: slide.slide,
                shapeIds: [sh.id],
                message: `Chart "${sh.name}" series "${ser.name}" contains missing or non-finite values`,
              })
            }
          }
        }
      }
    }

    // 2. Container-aware pairwise overlap
    const overlapSev = isEnabled('overlap')
    if (overlapSev) {
      const geomShapes = slide.shapes.filter(
        (s) => s.boundsResolved !== false && area(effectiveBounds(s)) > 0 && s.type !== 'line',
      )
      for (let i = 0; i < geomShapes.length; i++) {
        for (let j = i + 1; j < geomShapes.length; j++) {
          const a = geomShapes[i]!
          const b = geomShapes[j]!
          const ba = effectiveBounds(a)
          const bb = effectiveBounds(b)
          const ov = intersectionArea(ba, bb)
          if (ov <= 1) continue

          if (isContainedPair(a, b, profile.containmentOverlapThreshold)) {
            continue
          }

          const rotated = Math.abs(a.rotationDeg) > 1 || Math.abs(b.rotationDeg) > 1
          const rotationUncertain = a.rotationResolved === false || b.rotationResolved === false
          findings.push({
            ruleId: 'overlap',
            severity: overlapSev,
            confidence: rotated || rotationUncertain ? 'suspected' : 'confirmed',
            slide: slide.slide,
            shapeIds: [a.id, b.id],
            message: `"${a.name}" and "${b.name}" overlap (${Math.round(ov)} sq pt)${rotated ? ' [rotated AABB]' : rotationUncertain ? ' [rotation unresolved]' : ''}`,
            measured: Math.round(ov),
          })
        }
      }
    }

    // 3. Peer alignment drift (near-aligned peer shapes; skip container/child pairs to avoid card padding false positives)
    const alignSev = isEnabled('alignment')
    if (alignSev) {
      const peers = slide.shapes.filter(
        (s) =>
          s.boundsResolved !== false &&
          area(effectiveBounds(s)) > 0 &&
          s.type !== 'line' &&
          area(effectiveBounds(s)) / slideArea < 0.8,
      )
      const reportedPairs = new Set<string>()
      for (let i = 0; i < peers.length; i++) {
        for (let j = i + 1; j < peers.length; j++) {
          const a = peers[i]!
          const b = peers[j]!
          if (isContainedPair(a, b, profile.containmentOverlapThreshold)) continue
          const pairKey = `${a.id}:${b.id}`
          if (reportedPairs.has(pairKey)) continue

          const ba = effectiveBounds(a)
          const bb = effectiveBounds(b)
          const dLeft = Math.abs(ba.left - bb.left)
          const dTop = Math.abs(ba.top - bb.top)
          const drift =
            dLeft >= profile.alignmentMinDriftPt && dLeft <= profile.alignmentMaxDriftPt
              ? { axis: 'left', value: dLeft }
              : dTop >= profile.alignmentMinDriftPt && dTop <= profile.alignmentMaxDriftPt
                ? { axis: 'top', value: dTop }
                : null
          if (drift) {
            reportedPairs.add(pairKey)
            const rotationUncertain = a.rotationResolved === false || b.rotationResolved === false
            findings.push({
              ruleId: 'alignment',
              severity: alignSev,
              confidence: canvasKnown && !rotationUncertain ? 'confirmed' : 'suspected',
              slide: slide.slide,
              shapeIds: [a.id, b.id],
              message: `"${a.name}" and "${b.name}" are near-aligned on ${drift.axis} (off by ${Math.round(drift.value * 10) / 10}pt)${!canvasKnown ? ' [canvas unresolved]' : rotationUncertain ? ' [rotation unresolved]' : ''}`,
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
    profileFingerprint: computeProfileFingerprint(profile),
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
  bundleId: z.string().min(1),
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

export interface IssuedReviewBundle {
  bundleId: string
  deckKey: string
  deckRevision: string
  authorModelFamily: ModelFamily
  reviewedSlides: number[]
  totalSlides: number
  wholeDeck: boolean
  rubricIds: string[]
  passThreshold: number
  profileName?: string
  profileFingerprint?: string
  issuedAt: string
}

export interface IssueReviewBundleOptions {
  authorModelFamily?: ModelFamily
  reviewedSlides?: number[]
  totalSlides?: number
  rubricIds?: string[]
  passThreshold?: number
  profileName?: string
  profileFingerprint?: string
}

export interface CombinedGateResult {
  gateStatus: 'PASS' | 'FAIL'
  deckRevision: string
  bundleId?: string
  tier1Passed: boolean
  tier2Passed: boolean
  coverage: 'whole-deck' | 'partial-slides'
  reviewedSlides: number[]
  totalSlides: number
  wholeDeckPassed: boolean
  score: number
  passThreshold: number
  authorModelFamily: ModelFamily
  reviewerModelFamily: ModelFamily
  failedCriteria: Array<{ id: string; critical: boolean; evidence: string; shapeIds?: string[] }>
  recordedAt: string
}

export const VISUAL_VERDICT_JSON_SCHEMA = {
  type: 'object',
  required: ['deckRevision', 'bundleId', 'authorModelFamily', 'reviewerModelFamily', 'criteria'],
  properties: {
    deckRevision: { type: 'string' },
    bundleId: { type: 'string' },
    authorModelFamily: { enum: ['claude', 'gemini', 'openai', 'other'] },
    reviewerModelFamily: { enum: ['claude', 'gemini', 'openai', 'other'] },
    allowSameFamilyWaiver: { type: 'boolean', default: false },
    criteria: {
      type: 'array',
      items: {
        type: 'object',
        required: ['id', 'passed', 'evidence'],
        properties: {
          id: { enum: DEFAULT_VISUAL_RUBRIC.map((r) => r.id) },
          passed: { type: 'boolean' },
          evidence: { type: 'string' },
          shapeIds: { type: 'array', items: { type: 'string' } },
        },
      },
    },
  },
} as const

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

function isWholeDeckCoverage(reviewedSlides: number[], totalSlides: number): boolean {
  if (totalSlides <= 0) return reviewedSlides.length === 0
  if (reviewedSlides.length < totalSlides) return false
  const unique = new Set(reviewedSlides)
  for (let i = 1; i <= totalSlides; i++) {
    if (!unique.has(i)) return false
  }
  return true
}

export class VerdictStore {
  private verdicts = new Map<string, CombinedGateResult>()
  private bundles = new Map<string, IssuedReviewBundle>()

  issueReviewBundle(deckKey: string, deckRevision: string, opts: IssueReviewBundleOptions = {}): IssuedReviewBundle {
    const totalSlides = opts.totalSlides ?? opts.reviewedSlides?.length ?? 0
    const reviewedSlides = opts.reviewedSlides
      ? [...new Set(opts.reviewedSlides)].sort((a, b) => a - b)
      : Array.from({ length: totalSlides }, (_, i) => i + 1)
    const rubricIds =
      opts.rubricIds && opts.rubricIds.length > 0 ? [...opts.rubricIds] : DEFAULT_VISUAL_RUBRIC.map((r) => r.id)
    const bundle: IssuedReviewBundle = {
      bundleId: randomUUID(),
      deckKey,
      deckRevision,
      authorModelFamily: opts.authorModelFamily ?? 'other',
      reviewedSlides,
      totalSlides,
      wholeDeck: isWholeDeckCoverage(reviewedSlides, totalSlides),
      rubricIds,
      passThreshold: opts.passThreshold ?? 0.85,
      ...(opts.profileName ? { profileName: opts.profileName } : {}),
      ...(opts.profileFingerprint ? { profileFingerprint: opts.profileFingerprint } : {}),
      issuedAt: new Date().toISOString(),
    }
    this.bundles.set(bundle.bundleId, bundle)
    return bundle
  }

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

    if (tier1Report.revision !== currentRevision) {
      throw new Error(
        `STALE_TIER1_REPORT: Tier-1 report is for revision "${tier1Report.revision}", but current deck revision is "${currentRevision}".`,
      )
    }

    const issuedBundle = this.bundles.get(parsed.bundleId)
    if (!issuedBundle || issuedBundle.deckKey !== deckKey || issuedBundle.deckRevision !== currentRevision) {
      throw new Error(
        `INVALID_REVIEW_BUNDLE: bundleId "${parsed.bundleId}" does not match an active review bundle for revision "${currentRevision}".`,
      )
    }
    if (parsed.authorModelFamily !== issuedBundle.authorModelFamily) {
      throw new Error(
        `AUTHOR_FAMILY_MISMATCH: Submitted authorModelFamily "${parsed.authorModelFamily}" does not match issued bundle authorModelFamily "${issuedBundle.authorModelFamily}".`,
      )
    }
    if (issuedBundle.profileFingerprint && tier1Report.profileFingerprint !== issuedBundle.profileFingerprint) {
      throw new Error(
        `PROFILE_MISMATCH: Submitted Tier-1 quality profile (${tier1Report.profileFingerprint}) does not match the quality profile bound to review bundle "${parsed.bundleId}" (${issuedBundle.profileFingerprint}). Re-run deck_check with the same profile or issue a new bundle.`,
      )
    }
    const effectiveThreshold = issuedBundle.passThreshold ?? passThreshold

    const unknownProvenance = parsed.authorModelFamily === 'other' || parsed.reviewerModelFamily === 'other'
    if (
      (parsed.authorModelFamily === parsed.reviewerModelFamily || unknownProvenance) &&
      !parsed.allowSameFamilyWaiver
    ) {
      throw new Error(
        unknownProvenance
          ? 'SAME_FAMILY_REVIEW_REJECTED: Unknown ("other") model family provenance requires explicit allowSameFamilyWaiver: true.'
          : `SAME_FAMILY_REVIEW_REJECTED: Author and reviewer are both "${parsed.authorModelFamily}". Visual review requires a different model family (or explicit allowSameFamilyWaiver: true).`,
      )
    }

    const requiredRubricIds = issuedBundle ? new Set(issuedBundle.rubricIds) : null
    const rubricEntries = requiredRubricIds
      ? DEFAULT_VISUAL_RUBRIC.filter((r) => requiredRubricIds.has(r.id))
      : DEFAULT_VISUAL_RUBRIC
    const rubricById = new Map(rubricEntries.map((c) => [c.id, c]))
    const providedById = new Map<string, (typeof parsed.criteria)[number]>()
    for (const item of parsed.criteria) {
      if (!rubricById.has(item.id)) {
        throw new Error(`UNKNOWN_RUBRIC_CRITERION: Unknown rubric criterion "${item.id}"`)
      }
      if (providedById.has(item.id)) {
        throw new Error(`DUPLICATE_RUBRIC_CRITERION: Duplicate submission for rubric criterion "${item.id}"`)
      }
      providedById.set(item.id, item)
    }
    for (const req of rubricEntries) {
      if (!providedById.has(req.id)) {
        throw new Error(`INCOMPLETE_RUBRIC: Missing required rubric criterion "${req.id}"`)
      }
    }

    let passedCount = 0
    let criticalFail = false
    const failedCriteria: CombinedGateResult['failedCriteria'] = []

    for (const req of rubricEntries) {
      const item = providedById.get(req.id)!
      if (item.passed) {
        passedCount++
      } else {
        if (req.critical) criticalFail = true
        failedCriteria.push({
          id: req.id,
          critical: req.critical,
          evidence: item.evidence,
          ...(item.shapeIds ? { shapeIds: item.shapeIds } : {}),
        })
      }
    }

    const score = Math.round((passedCount / rubricEntries.length) * 1000) / 1000
    const tier2Passed = !criticalFail && score >= effectiveThreshold
    const tier1Passed = tier1Report.passed
    const totalSlides = issuedBundle.totalSlides
    const reviewedSlides = issuedBundle.reviewedSlides
    const wholeDeck = issuedBundle.wholeDeck
    const gateStatus: 'PASS' | 'FAIL' = tier1Passed && tier2Passed ? 'PASS' : 'FAIL'
    const result: CombinedGateResult = {
      gateStatus,
      deckRevision: currentRevision,
      bundleId: parsed.bundleId,
      tier1Passed,
      tier2Passed,
      coverage: wholeDeck ? 'whole-deck' : 'partial-slides',
      reviewedSlides,
      totalSlides,
      wholeDeckPassed: gateStatus === 'PASS' && wholeDeck,
      score,
      passThreshold: effectiveThreshold,
      authorModelFamily: parsed.authorModelFamily,
      reviewerModelFamily: parsed.reviewerModelFamily,
      failedCriteria,
      recordedAt: new Date().toISOString(),
    }

    // Do not let a partial-slide verdict overwrite a whole-deck PASS verdict on the same revision
    const existing = this.verdicts.get(deckKey)
    if (!existing || existing.deckRevision !== currentRevision || wholeDeck || !existing.wholeDeckPassed) {
      this.verdicts.set(deckKey, result)
    }
    return result
  }

  getValidVerdict(
    deckKey: string,
    currentRevision: string,
    options?: { requireWholeDeck?: boolean },
  ): CombinedGateResult | null {
    const existing = this.verdicts.get(deckKey)
    if (!existing) return null
    if (existing.deckRevision !== currentRevision) {
      this.verdicts.delete(deckKey)
      return null
    }
    if (options?.requireWholeDeck && !existing.wholeDeckPassed) return null
    return existing
  }

  invalidate(deckKey: string): void {
    this.verdicts.delete(deckKey)
    for (const [bundleId, b] of this.bundles) {
      if (b.deckKey === deckKey) this.bundles.delete(bundleId)
    }
  }
}
