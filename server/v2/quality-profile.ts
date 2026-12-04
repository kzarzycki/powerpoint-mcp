import { z } from 'zod'
import { HexColorSchema } from './deck-model.ts'

export const RuleSeveritySchema = z.enum(['error', 'warn', 'info', 'off'])
export type RuleSeverity = z.infer<typeof RuleSeveritySchema>

export const QualityRuleIdSchema = z.enum([
  'bounds',
  'margin',
  'overlap',
  'alignment',
  'contrast',
  'palette',
  'typography_floor',
  'typography_font',
  'empty_text',
  'unused_placeholder',
  'tiny_shape',
  'background_cover',
  'text_overflow',
  'chart_structure',
])
export type QualityRuleId = z.infer<typeof QualityRuleIdSchema>

export const QualityProfileSchema = z
  .object({
    name: z.string().default('default'),
    minMarginPt: z.number().min(0).default(36),
    minFontSizePt: z.number().positive().default(14),
    contrastBodyRatio: z.number().min(1).max(21).default(4.5),
    contrastLargeRatio: z.number().min(1).max(21).default(3.0),
    largeTextPt: z.number().positive().default(18),
    largeBoldTextPt: z.number().positive().default(14),
    paletteToleranceRgb: z.number().min(0).default(35),
    paletteStrict: z.boolean().default(false),
    alignmentMinDriftPt: z.number().positive().default(2),
    alignmentMaxDriftPt: z.number().positive().default(12),
    tinyShapeMaxPt: z.number().positive().default(10),
    backgroundCoverRatio: z.number().min(0.5).max(1).default(0.9),
    overflowRatioThreshold: z.number().min(1).default(1.15),
    containmentOverlapThreshold: z.number().min(0.5).max(1).default(0.85),
    allowedFonts: z.array(z.string()).optional(),
    brandPalette: z.array(HexColorSchema).optional(),
    visualPassThreshold: z.number().min(0).max(1).default(0.85),
    ruleSeverities: z.partialRecord(QualityRuleIdSchema, RuleSeveritySchema).optional(),
  })
  .refine((profile) => profile.alignmentMinDriftPt < profile.alignmentMaxDriftPt, {
    message: 'alignmentMinDriftPt must be strictly less than alignmentMaxDriftPt',
    path: ['alignmentMinDriftPt'],
  })

export type QualityProfile = z.infer<typeof QualityProfileSchema>
export type QualityProfileInput = z.input<typeof QualityProfileSchema>

export const DEFAULT_QUALITY_PROFILE: QualityProfile = QualityProfileSchema.parse({})

export function resolveQualityProfile(input?: QualityProfileInput): QualityProfile {
  return QualityProfileSchema.parse(input ?? {})
}
