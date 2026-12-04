import { DOMParser } from '@xmldom/xmldom'
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { buildChartXml } from '../chart-builder.ts'
import { applyDrawingMlTransforms, DEFAULT_THEME, resolveColorElement, wcagContrastRatio } from './deck-model.ts'
import { buildSyntheticPptx, extractDeckModelFromZip } from './offline-extractor.ts'
import { DEFAULT_VISUAL_RUBRIC, lintDeckModel, VerdictStore } from './quality-engine.ts'
import { QualityProfileSchema } from './quality-profile.ts'

function allPassingCriteria() {
  return DEFAULT_VISUAL_RUBRIC.map((c) => ({
    id: c.id,
    passed: true,
    evidence: `Verified ${c.id}`,
  }))
}

describe('v2 deck-model color resolution & WCAG contrast', () => {
  it('resolves srgbClr, sysClr (lastClr), and schemeClr with clrMap', () => {
    const parser = new DOMParser()
    const xml = `<root xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">
      <a:solidFill id="s1"><a:srgbClr val="1a2b3c"/></a:solidFill>
      <a:solidFill id="s2"><a:sysClr val="windowText" lastClr="112233"/></a:solidFill>
      <a:solidFill id="s3"><a:schemeClr val="tx1"/></a:solidFill>
      <a:solidFill id="s4"><a:schemeClr val="accent1"><a:tint val="50000"/></a:schemeClr></a:solidFill>
      <a:solidFill id="s5"><a:srgbClr val="FFFFFF"><a:shade val="50000"/><a:alpha val="50000"/></a:srgbClr></a:solidFill>
    </root>`
    const doc = parser.parseFromString(xml, 'text/xml')
    const fills = doc.getElementsByTagNameNS('http://schemas.openxmlformats.org/drawingml/2006/main', 'solidFill')

    expect(resolveColorElement(fills[0]!, DEFAULT_THEME)).toEqual({ status: 'resolved', hex: '#1A2B3C' })
    expect(resolveColorElement(fills[1]!, DEFAULT_THEME)).toEqual({ status: 'resolved', hex: '#112233' })
    expect(resolveColorElement(fills[2]!, DEFAULT_THEME)).toEqual({ status: 'resolved', hex: '#000000' })

    const tinted = resolveColorElement(fills[3]!, DEFAULT_THEME)
    expect(tinted.status).toBe('resolved')
    if (tinted.status === 'resolved') {
      // #4472C4 tinted 50% toward white should be lighter than base
      expect(tinted.hex).not.toBe('#4472C4')
    }

    const shaded = resolveColorElement(fills[4]!, DEFAULT_THEME)
    expect(shaded).toEqual({ status: 'resolved', hex: '#808080', alpha: 0.5 })
  })

  it('applies lumMod / lumOff transforms cleanly', () => {
    const darker = applyDrawingMlTransforms('#4472C4', { lumMod: 50_000 })
    const lighter = applyDrawingMlTransforms('#4472C4', { lumMod: 50_000, lumOff: 50_000 })
    expect(darker.hex).not.toBe('#4472C4')
    expect(lighter.hex).not.toBe(darker.hex)
  })

  it('computes exact WCAG 2.1 contrast ratios', () => {
    expect(wcagContrastRatio('#000000', '#FFFFFF')).toBe(21)
    expect(wcagContrastRatio('#FFFFFF', '#FFFFFF')).toBe(1)
    expect(wcagContrastRatio('#767676', '#FFFFFF')).toBeGreaterThanOrEqual(4.5)
    expect(wcagContrastRatio('#CCCCCC', '#FFFFFF')).toBeLessThan(2)
  })
})

describe('v2 offline-extractor + deterministic quality-engine', () => {
  it('extracts a clean golden synthetic .pptx with zero errors and zero warnings', async () => {
    const buf = await buildSyntheticPptx({
      theme: {
        name: 'Slate Clean',
        majorFont: 'Liberation Sans',
        minorFont: 'Liberation Sans',
        colors: {
          dk1: '#0F172A',
          lt1: '#FFFFFF',
          lt2: '#F1F5F9',
          accent1: '#1D4ED8',
        },
      },
      slides: [
        {
          backgroundHex: '#FFFFFF',
          notes: 'Speaker notes for slide 1.',
          shapes: [
            {
              id: '2',
              name: 'Title',
              left: 48,
              top: 40,
              width: 864,
              height: 54,
              text: 'Q4 Platform Reliability Update',
              fontFamily: 'Liberation Sans',
              fontSizePt: 28,
              fontColorHex: '#0F172A',
              bold: true,
            },
            // Card container (no text, behind child text)
            {
              id: '3',
              name: 'Card 1 Bg',
              left: 48,
              top: 120,
              width: 416,
              height: 360,
              fillHex: '#F1F5F9',
            },
            // Text intentionally contained inside Card 1
            {
              id: '4',
              name: 'Card 1 Text',
              left: 68,
              top: 144,
              width: 376,
              height: 120,
              text: '99.98% uptime across all production clusters.',
              fontFamily: 'Liberation Sans',
              fontSizePt: 18,
              fontColorHex: '#0F172A',
            },
            // Second card cleanly separated (aligned on top=120, no overlap)
            {
              id: '5',
              name: 'Card 2 Bg',
              left: 496,
              top: 120,
              width: 416,
              height: 360,
              fillHex: '#1D4ED8',
            },
            {
              id: '6',
              name: 'Card 2 Text',
              left: 516,
              top: 144,
              width: 376,
              height: 120,
              text: '64% drop in tool token spend after v2 redesign.',
              fontFamily: 'Liberation Sans',
              fontSizePt: 18,
              fontColorHex: '#FFFFFF',
            },
          ],
        },
      ],
    })

    const zip = await JSZip.loadAsync(buf)
    const deck = await extractDeckModelFromZip(zip, { filePath: 'golden.pptx' })

    expect(deck.slideWidth).toBe(960)
    expect(deck.slideHeight).toBe(540)
    expect(deck.slides).toHaveLength(1)
    expect(deck.slides[0]!.slide).toBe(1)
    expect(deck.slides[0]!.notes).toBe('Speaker notes for slide 1.')
    expect(deck.slides[0]!.contentHash).toHaveLength(16)

    const report = lintDeckModel(deck)
    expect(report.passed).toBe(true)
    expect(report.summary.errors).toBe(0)
    expect(report.summary.warnings).toBe(0)

    // V4 mutation guard: raising minFontSizePt to 22 must turn the golden deck RED
    const mutated = lintDeckModel(deck, { minFontSizePt: 22 })
    expect(mutated.passed).toBe(false)
    expect(mutated.findings.some((f) => f.ruleId === 'typography_floor')).toBe(true)
  })

  it('invalidates slide contentHash when the theme XML changes', async () => {
    const baseSpec = {
      slides: [
        {
          shapes: [
            {
              id: '2',
              name: 'Title',
              left: 48,
              top: 48,
              width: 800,
              height: 60,
              text: 'Theme Hash Test',
              fontSizePt: 28,
            },
          ],
        },
      ],
    }
    const bufA = await buildSyntheticPptx({ ...baseSpec, theme: { colors: { accent1: '#1D4ED8' } } })
    const bufB = await buildSyntheticPptx({ ...baseSpec, theme: { colors: { accent1: '#DC2626' } } })

    const deckA = await extractDeckModelFromZip(await JSZip.loadAsync(bufA))
    const deckB = await extractDeckModelFromZip(await JSZip.loadAsync(bufB))

    expect(deckA.slides[0]!.contentHash).not.toBe(deckB.slides[0]!.contentHash)
    expect(deckA.revision).not.toBe(deckB.revision)
  })

  it('catches seeded bounds, margin, overlap, contrast, typography, palette, tiny, empty, overflow, and chart defects', async () => {
    const badChartXml = buildChartXml(
      'column',
      'Mismatched Chart',
      ['Q1', 'Q2', 'Q3'],
      [
        { name: 'Revenue', values: [10, 20] }, // 2 values vs 3 categories!
      ],
    )

    const buf = await buildSyntheticPptx({
      theme: {
        majorFont: 'Liberation Sans',
        minorFont: 'Liberation Sans',
        colors: { dk1: '#0F172A', lt1: '#FFFFFF', accent1: '#1D4ED8' },
      },
      slides: [
        {
          backgroundHex: '#FFFFFF',
          shapes: [
            // Edge-crowded (in-bounds, violates 36pt margin)
            {
              id: '9',
              name: 'Crowded Label',
              left: 10,
              top: 10,
              width: 220,
              height: 36,
              text: 'Too close to edge',
              fontFamily: 'Liberation Sans',
              fontSizePt: 16,
              fontColorHex: '#0F172A',
            },
            // Off-slide + low contrast + sub-floor font + off-whitelist font
            {
              id: '10',
              name: 'Broken Box',
              left: 880,
              top: 10,
              width: 150,
              height: 50,
              text: 'Tiny low contrast',
              fontFamily: 'Comic Sans MS',
              fontSizePt: 9,
              fontColorHex: '#DDDDDD',
            },
            // Overlapping siblings (neither contains the other)
            {
              id: '11',
              name: 'Overlap A',
              left: 60,
              top: 120,
              width: 200,
              height: 100,
              fillHex: '#FF00FF', // off-palette!
              text: 'First box',
              fontSizePt: 16,
              fontColorHex: '#0F172A',
            },
            {
              id: '12',
              name: 'Overlap B',
              left: 180,
              top: 125, // 5pt alignment drift from 120!
              width: 200,
              height: 100,
              text: 'Second box',
              fontSizePt: 16,
              fontColorHex: '#0F172A',
            },
            // Tiny shape
            {
              id: '13',
              name: 'Dot',
              left: 500,
              top: 400,
              width: 5,
              height: 5,
              fillHex: '#0F172A',
            },
            // Empty textbox
            {
              id: '14',
              name: 'Empty Box',
              left: 500,
              top: 300,
              width: 120,
              height: 40,
              text: '   ',
            },
            // Unused placeholder default prompt
            {
              id: '15',
              name: 'Title Placeholder',
              left: 60,
              top: 260,
              width: 300,
              height: 40,
              text: 'Click to add title',
              fontSizePt: 18,
              fontColorHex: '#0F172A',
              placeholder: { type: 'title', idx: 0 },
            },
            // Overflowing text box
            {
              id: '16',
              name: 'Overflow Box',
              left: 60,
              top: 340,
              width: 120,
              height: 30,
              text: 'This is a very long paragraph that certainly overflows a 120 by 30 point container box by several lines.',
              fontSizePt: 16,
              fontColorHex: '#0F172A',
            },
          ],
          chart: {
            id: '20',
            name: 'Revenue Chart',
            left: 500,
            top: 120,
            width: 380,
            height: 220,
            chartXml: badChartXml,
          },
        },
      ],
    })

    const deck = await extractDeckModelFromZip(await JSZip.loadAsync(buf))
    const report = lintDeckModel(deck)
    expect(report.passed).toBe(false)

    const ruleIds = new Set(report.findings.map((f) => f.ruleId))
    expect(ruleIds.has('bounds')).toBe(true)
    expect(ruleIds.has('margin')).toBe(true)
    expect(ruleIds.has('overlap')).toBe(true)
    expect(ruleIds.has('alignment')).toBe(true)
    expect(ruleIds.has('contrast')).toBe(true)
    expect(ruleIds.has('palette')).toBe(true)
    expect(ruleIds.has('typography_floor')).toBe(true)
    expect(ruleIds.has('typography_font')).toBe(true)
    expect(ruleIds.has('tiny_shape')).toBe(true)
    expect(ruleIds.has('empty_text')).toBe(true)
    expect(ruleIds.has('unused_placeholder')).toBe(true)
    expect(ruleIds.has('text_overflow')).toBe(true)
    expect(ruleIds.has('chart_structure')).toBe(true)

    const overflow = report.findings.find((f) => f.ruleId === 'text_overflow')
    expect(overflow?.confidence).toBe('suspected')

    // Brand strict mode promotes palette violation to error
    const strictReport = lintDeckModel(deck, { brandPalette: ['#0F172A', '#FFFFFF', '#1D4ED8'] })
    const paletteFinding = strictReport.findings.find((f) => f.ruleId === 'palette')
    expect(paletteFinding?.severity).toBe('error')
  })

  it('marks rotated shape overlaps as suspected and non-solid contrast as unevaluated', async () => {
    const buf = await buildSyntheticPptx({
      slides: [
        {
          shapes: [
            {
              id: '1',
              name: 'Rotated A',
              left: 100,
              top: 100,
              width: 150,
              height: 80,
              rotationDeg: 45,
              text: 'Hello',
              fontSizePt: 16,
              fontColorHex: '#000000',
            },
            {
              id: '2',
              name: 'Rotated B',
              left: 200,
              top: 100,
              width: 150,
              height: 80,
              rotationDeg: -45,
              text: 'World',
              fontSizePt: 16,
              fontColorHex: '#000000',
            },
          ],
        },
      ],
    })
    const deck = await extractDeckModelFromZip(await JSZip.loadAsync(buf))
    // Simulate picture background to test unevaluated contrast
    deck.slides[0]!.background = { kind: 'picture' }

    const report = lintDeckModel(deck)
    const ov = report.findings.find((f) => f.ruleId === 'overlap')
    expect(ov?.confidence).toBe('suspected')

    const contrastUneval = report.findings.find((f) => f.ruleId === 'contrast')
    expect(contrastUneval?.confidence).toBe('unevaluated')
    expect(contrastUneval?.severity).toBe('info')
    expect(report.summary.unevaluated).toBeGreaterThanOrEqual(1)
  })

  it('rejects malformed QualityProfile inputs via Zod schema (V10)', () => {
    expect(() => QualityProfileSchema.parse({ minFontSizePt: -5 })).toThrow()
    expect(() => QualityProfileSchema.parse({ contrastBodyRatio: 99 })).toThrow()
    expect(() => QualityProfileSchema.parse({ brandPalette: ['not-a-hex'] })).toThrow()
  })
})

describe('v2 closed-loop Tier-2 VerdictStore', () => {
  const cleanTier1 = {
    revision: 'rev-1',
    profile: 'default',
    passed: true,
    summary: { slidesChecked: 1, errors: 0, warnings: 0, info: 0, unevaluated: 0 },
    findings: [],
  }

  it('enforces cross-family review, revision binding, rubric completeness, and invalidation', () => {
    const store = new VerdictStore()

    // Rejects same-family review without waiver
    expect(() =>
      store.evaluateAndRecord('deck-1', 'rev-1', cleanTier1, {
        deckRevision: 'rev-1',
        authorModelFamily: 'gemini',
        reviewerModelFamily: 'gemini',
        allowSameFamilyWaiver: false,
        criteria: allPassingCriteria(),
      }),
    ).toThrow(/SAME_FAMILY_REVIEW_REJECTED/)

    // Rejects stale revision
    expect(() =>
      store.evaluateAndRecord('deck-1', 'rev-2', cleanTier1, {
        deckRevision: 'rev-1',
        authorModelFamily: 'gemini',
        reviewerModelFamily: 'openai',
        allowSameFamilyWaiver: false,
        criteria: allPassingCriteria(),
      }),
    ).toThrow(/STALE_REVISION/)

    // Accepts valid cross-family verdict
    const verdict = store.evaluateAndRecord('deck-1', 'rev-1', cleanTier1, {
      deckRevision: 'rev-1',
      authorModelFamily: 'gemini',
      reviewerModelFamily: 'openai',
      allowSameFamilyWaiver: false,
      criteria: allPassingCriteria(),
    })
    expect(verdict.gateStatus).toBe('PASS')
    expect(verdict.score).toBe(1)
    expect(store.getValidVerdict('deck-1', 'rev-1')).toEqual(verdict)

    // Automatically invalidates when deck moves to a new revision
    expect(store.getValidVerdict('deck-1', 'rev-2')).toBeNull()
  })

  it('fails the combined gate on a critical rubric criterion failure even if score >= threshold', () => {
    const store = new VerdictStore()
    const criteria = allPassingCriteria().map((c) =>
      c.id === 'design_legibility' ? { ...c, passed: false, evidence: 'Text clipped on card 2' } : c,
    )
    const verdict = store.evaluateAndRecord(
      'deck-2',
      'rev-1',
      cleanTier1,
      {
        deckRevision: 'rev-1',
        authorModelFamily: 'claude',
        reviewerModelFamily: 'openai',
        allowSameFamilyWaiver: false,
        criteria,
      },
      0.5, // low numeric threshold — critical fail must STILL fail the gate!
    )
    expect(verdict.tier2Passed).toBe(false)
    expect(verdict.gateStatus).toBe('FAIL')
    expect(verdict.failedCriteria).toHaveLength(1)
    expect(verdict.failedCriteria[0]!.critical).toBe(true)
  })
})
