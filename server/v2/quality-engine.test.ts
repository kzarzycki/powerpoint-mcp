import { DOMParser } from '@xmldom/xmldom'
import JSZip from 'jszip'
import { describe, expect, it } from 'vitest'
import { buildChartXml } from '../chart-builder.ts'
import {
  applyDrawingMlTransforms,
  BoundsSchema,
  DEFAULT_THEME,
  DeckModelSchema,
  resolveColorElement,
  wcagContrastRatio,
} from './deck-model.ts'
import { buildSyntheticPptx, extractDeckModelFromZip } from './offline-extractor.ts'
import { computeProfileFingerprint, DEFAULT_VISUAL_RUBRIC, lintDeckModel, VerdictStore } from './quality-engine.ts'
import { QualityProfileSchema, resolveQualityProfile } from './quality-profile.ts'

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
  const defaultProfileFp = computeProfileFingerprint(resolveQualityProfile())
  const cleanTier1 = {
    revision: 'rev-1',
    profile: 'default',
    profileFingerprint: defaultProfileFp,
    passed: true,
    summary: { slidesChecked: 1, errors: 0, warnings: 0, info: 0, unevaluated: 0 },
    findings: [],
  }

  it('enforces cross-family review, revision binding, rubric completeness, and invalidation', () => {
    const store = new VerdictStore()
    const b1 = store.issueReviewBundle('deck-1', 'rev-1', { authorModelFamily: 'gemini', totalSlides: 1 })

    // Rejects same-family review without waiver
    expect(() =>
      store.evaluateAndRecord('deck-1', 'rev-1', cleanTier1, {
        deckRevision: 'rev-1',
        bundleId: b1.bundleId,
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
        bundleId: b1.bundleId,
        authorModelFamily: 'gemini',
        reviewerModelFamily: 'openai',
        allowSameFamilyWaiver: false,
        criteria: allPassingCriteria(),
      }),
    ).toThrow(/STALE_REVISION/)

    // Accepts valid cross-family verdict bound to issued bundle
    const verdict = store.evaluateAndRecord('deck-1', 'rev-1', cleanTier1, {
      deckRevision: 'rev-1',
      bundleId: b1.bundleId,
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
    const b2 = store.issueReviewBundle('deck-2', 'rev-1', {
      authorModelFamily: 'claude',
      totalSlides: 1,
      passThreshold: 0.5, // low numeric threshold — critical fail must STILL fail the gate!
    })
    const criteria = allPassingCriteria().map((c) =>
      c.id === 'design_legibility' ? { ...c, passed: false, evidence: 'Text clipped on card 2' } : c,
    )
    const verdict = store.evaluateAndRecord('deck-2', 'rev-1', cleanTier1, {
      deckRevision: 'rev-1',
      bundleId: b2.bundleId,
      authorModelFamily: 'claude',
      reviewerModelFamily: 'openai',
      allowSameFamilyWaiver: false,
      criteria,
    })
    expect(verdict.tier2Passed).toBe(false)
    expect(verdict.gateStatus).toBe('FAIL')
    expect(verdict.failedCriteria).toHaveLength(1)
    expect(verdict.failedCriteria[0]!.critical).toBe(true)
  })

  it('enforces required bundleId, bound author/threshold, unknown-family waiver, and exact rubric membership (P1-B)', () => {
    const store = new VerdictStore()
    const geminiBundle = store.issueReviewBundle('deck-3', 'rev-1', {
      authorModelFamily: 'gemini',
      totalSlides: 1,
      passThreshold: 0.95,
    })
    const otherBundle = store.issueReviewBundle('deck-3', 'rev-1', {
      authorModelFamily: 'other',
      totalSlides: 1,
    })

    // Rejects submission without bundleId (cannot bypass issued bundle!)
    expect(() =>
      store.evaluateAndRecord('deck-3', 'rev-1', cleanTier1, {
        deckRevision: 'rev-1',
        authorModelFamily: 'gemini',
        reviewerModelFamily: 'openai',
        allowSameFamilyWaiver: false,
        criteria: allPassingCriteria(),
      } as unknown as Parameters<VerdictStore['evaluateAndRecord']>[3]),
    ).toThrow()

    // Rejects spoofing a known family when bundle was issued with 'other'
    expect(() =>
      store.evaluateAndRecord('deck-3', 'rev-1', cleanTier1, {
        deckRevision: 'rev-1',
        bundleId: otherBundle.bundleId,
        authorModelFamily: 'gemini',
        reviewerModelFamily: 'openai',
        allowSameFamilyWaiver: false,
        criteria: allPassingCriteria(),
      }),
    ).toThrow(/AUTHOR_FAMILY_MISMATCH/)

    // Rejects 'other' provenance without explicit waiver even when bundle matches
    expect(() =>
      store.evaluateAndRecord('deck-3', 'rev-1', cleanTier1, {
        deckRevision: 'rev-1',
        bundleId: otherBundle.bundleId,
        authorModelFamily: 'other',
        reviewerModelFamily: 'openai',
        allowSameFamilyWaiver: false,
        criteria: allPassingCriteria(),
      }),
    ).toThrow(/SAME_FAMILY_REVIEW_REJECTED/)

    // Enforces issued passThreshold (0.95) even if caller passes lower threshold (0.5) at submit time
    const oneNonCritFail = allPassingCriteria().map((c) =>
      c.id === 'coherence_style' ? { ...c, passed: false, evidence: 'Minor style drift' } : c,
    )
    const thresholdCheck = store.evaluateAndRecord(
      'deck-3',
      'rev-1',
      cleanTier1,
      {
        deckRevision: 'rev-1',
        bundleId: geminiBundle.bundleId,
        authorModelFamily: 'gemini',
        reviewerModelFamily: 'openai',
        allowSameFamilyWaiver: false,
        criteria: oneNonCritFail,
      },
      0.5, // ignored in favor of bundle's bound 0.95!
    )
    expect(thresholdCheck.passThreshold).toBe(0.95)
    expect(thresholdCheck.gateStatus).toBe('FAIL')

    // Rejects unknown criterion ID
    expect(() =>
      store.evaluateAndRecord('deck-3', 'rev-1', cleanTier1, {
        deckRevision: 'rev-1',
        bundleId: geminiBundle.bundleId,
        authorModelFamily: 'gemini',
        reviewerModelFamily: 'openai',
        allowSameFamilyWaiver: false,
        criteria: [...allPassingCriteria(), { id: 'made_up_rule', passed: true, evidence: 'x' }],
      }),
    ).toThrow(/UNKNOWN_RUBRIC_CRITERION/)

    // Rejects duplicate criterion ID
    const firstCrit = allPassingCriteria()[0]!
    expect(() =>
      store.evaluateAndRecord('deck-3', 'rev-1', cleanTier1, {
        deckRevision: 'rev-1',
        bundleId: geminiBundle.bundleId,
        authorModelFamily: 'gemini',
        reviewerModelFamily: 'openai',
        allowSameFamilyWaiver: false,
        criteria: [...allPassingCriteria(), firstCrit],
      }),
    ).toThrow(/DUPLICATE_RUBRIC_CRITERION/)

    // Rejects mismatched Tier-1 report revision
    expect(() =>
      store.evaluateAndRecord('deck-3', 'rev-2', cleanTier1, {
        deckRevision: 'rev-2',
        bundleId: geminiBundle.bundleId,
        authorModelFamily: 'gemini',
        reviewerModelFamily: 'openai',
        allowSameFamilyWaiver: false,
        criteria: allPassingCriteria(),
      }),
    ).toThrow(/STALE_TIER1_REPORT/)

    // Rejects wrong bundleId
    expect(() =>
      store.evaluateAndRecord('deck-3', 'rev-1', cleanTier1, {
        deckRevision: 'rev-1',
        bundleId: 'wrong-bundle',
        authorModelFamily: 'gemini',
        reviewerModelFamily: 'openai',
        allowSameFamilyWaiver: false,
        criteria: allPassingCriteria(),
      }),
    ).toThrow(/INVALID_REVIEW_BUNDLE/)

    // Accepts valid submission matching issued bundle
    const accepted = store.evaluateAndRecord('deck-3', 'rev-1', cleanTier1, {
      deckRevision: 'rev-1',
      bundleId: geminiBundle.bundleId,
      authorModelFamily: 'gemini',
      reviewerModelFamily: 'openai',
      allowSameFamilyWaiver: false,
      criteria: allPassingCriteria(),
    })
    expect(accepted.gateStatus).toBe('PASS')
    expect(accepted.bundleId).toBe(geminiBundle.bundleId)

    // P1-B: Rejects submitting a Tier-1 report computed under a weaker profile than the issued bundle!
    const strictProfile = resolveQualityProfile({
      name: 'default',
      minFontSizePt: 18,
      ruleSeverities: { margin: 'error' },
    })
    const weakProfile = resolveQualityProfile({ name: 'default', minFontSizePt: 8, ruleSeverities: { margin: 'off' } })
    const strictFp = computeProfileFingerprint(strictProfile)
    const weakFp = computeProfileFingerprint(weakProfile)
    expect(strictFp).not.toBe(weakFp)

    const strictBundle = store.issueReviewBundle('deck-3', 'rev-1', {
      authorModelFamily: 'gemini',
      totalSlides: 1,
      profileName: strictProfile.name,
      profileFingerprint: strictFp,
    })
    expect(() =>
      store.evaluateAndRecord(
        'deck-3',
        'rev-1',
        { ...cleanTier1, profile: weakProfile.name, profileFingerprint: weakFp },
        {
          deckRevision: 'rev-1',
          bundleId: strictBundle.bundleId,
          authorModelFamily: 'gemini',
          reviewerModelFamily: 'openai',
          allowSameFamilyWaiver: false,
          criteria: allPassingCriteria(),
        },
      ),
    ).toThrow(/PROFILE_MISMATCH/)

    // Accepts submission when Tier-1 report matches the issued strict profile fingerprint
    const strictAccepted = store.evaluateAndRecord(
      'deck-3',
      'rev-1',
      { ...cleanTier1, profile: strictProfile.name, profileFingerprint: strictFp },
      {
        deckRevision: 'rev-1',
        bundleId: strictBundle.bundleId,
        authorModelFamily: 'gemini',
        reviewerModelFamily: 'openai',
        allowSameFamilyWaiver: false,
        criteria: allPassingCriteria(),
      },
    )
    expect(strictAccepted.gateStatus).toBe('PASS')
  })

  it('downgrades overlap, bounds, and margin findings to suspected when rotation or canvas dimensions are unresolved (P1-D)', () => {
    const uncertainDeck = DeckModelSchema.parse({
      source: 'live',
      revision: 'live-r1',
      slideWidth: 960,
      slideHeight: 540,
      canvasDimensionsResolved: false,
      themeResolved: false,
      themes: [{ ...DEFAULT_THEME }],
      theme: { ...DEFAULT_THEME },
      layouts: [],
      slides: [
        {
          slide: 1,
          id: 's-1',
          layout: 'Blank',
          background: { kind: 'unknown', reason: 'not reported' },
          shapes: [
            {
              id: 'sh-1',
              name: 'Box A',
              type: 'shape',
              bounds: { left: 10, top: 100, width: 200, height: 100 },
              boundsResolved: true,
              rotationDeg: 0,
              rotationResolved: false,
              zOrder: 0,
              fill: { kind: 'solid', color: { status: 'resolved', hex: '#FFFFFF', alpha: 1 } },
              text: {
                fullText: 'Hello',
                paragraphs: [
                  {
                    text: 'Hello',
                    level: 0,
                    runs: [{ text: 'Hello', fontSizePt: 18, color: { status: 'resolved', hex: '#000000', alpha: 1 } }],
                  },
                ],
              },
            },
            {
              id: 'sh-2',
              name: 'Box B',
              type: 'shape',
              bounds: { left: 150, top: 120, width: 850, height: 100 },
              boundsResolved: true,
              rotationDeg: 0,
              rotationResolved: false,
              zOrder: 1,
              fill: { kind: 'solid', color: { status: 'resolved', hex: '#FFFFFF', alpha: 1 } },
              text: {
                fullText: 'World',
                paragraphs: [
                  {
                    text: 'World',
                    level: 0,
                    runs: [{ text: 'World', fontSizePt: 18, color: { status: 'resolved', hex: '#000000', alpha: 1 } }],
                  },
                ],
              },
            },
          ],
        },
      ],
    })

    const rep = lintDeckModel(uncertainDeck)
    const overlapFinding = rep.findings.find((f) => f.ruleId === 'overlap')
    expect(overlapFinding).toBeDefined()
    expect(overlapFinding?.confidence).toBe('suspected')

    const boundsFindings = rep.findings.filter((f) => f.ruleId === 'bounds' && f.shapeIds.length > 0)
    expect(boundsFindings.length).toBeGreaterThan(0)
    for (const bf of boundsFindings) {
      expect(bf.confidence).toBe('suspected')
    }
    expect(rep.findings.some((f) => f.ruleId === 'bounds' && f.confidence === 'unevaluated')).toBe(true)

    const marginFinding = rep.findings.find((f) => f.ruleId === 'margin')
    expect(marginFinding).toBeDefined()
    expect(marginFinding?.confidence).toBe('suspected')

    // P2-NEW-01: Alignment confidence MUST also be downgraded to 'suspected' when canvas dimensions are unresolved,
    // even when shape rotations ARE resolved!
    const canvasUncertainAlignDeck = DeckModelSchema.parse({
      source: 'live',
      revision: 'live-r2',
      slideWidth: 960,
      slideHeight: 540,
      canvasDimensionsResolved: false,
      themeResolved: true,
      themes: [{ ...DEFAULT_THEME }],
      theme: { ...DEFAULT_THEME },
      layouts: [],
      slides: [
        {
          slide: 1,
          id: 's-1',
          layout: 'Blank',
          background: { kind: 'solid', color: { status: 'resolved', hex: '#FFFFFF', alpha: 1 } },
          shapes: [
            {
              id: 'a-1',
              name: 'Card 1',
              type: 'shape',
              bounds: { left: 60, top: 100, width: 200, height: 80 },
              boundsResolved: true,
              rotationDeg: 0,
              rotationResolved: true,
              zOrder: 0,
              fill: { kind: 'solid', color: { status: 'resolved', hex: '#FFFFFF', alpha: 1 } },
            },
            {
              id: 'a-2',
              name: 'Card 2',
              type: 'shape',
              bounds: { left: 64, top: 220, width: 200, height: 80 },
              boundsResolved: true,
              rotationDeg: 0,
              rotationResolved: true,
              zOrder: 1,
              fill: { kind: 'solid', color: { status: 'resolved', hex: '#FFFFFF', alpha: 1 } },
            },
          ],
        },
      ],
    })
    const alignRep = lintDeckModel(canvasUncertainAlignDeck)
    const alignFinding = alignRep.findings.find((f) => f.ruleId === 'alignment')
    expect(alignFinding).toBeDefined()
    expect(alignFinding?.confidence).toBe('suspected')
  })
})

describe('v2 independent raw-XML OOXML fixtures & P1/P2 edge cases', () => {
  it('applies DrawingML color transforms in exact document order and enforces Bounds & QualityProfile invariants', () => {
    const tintThenShade = applyDrawingMlTransforms('#4472C4', [
      { kind: 'tint', val: 50_000 },
      { kind: 'shade', val: 50_000 },
    ])
    const shadeThenTint = applyDrawingMlTransforms('#4472C4', [
      { kind: 'shade', val: 50_000 },
      { kind: 'tint', val: 50_000 },
    ])
    expect(tintThenShade.hex).not.toBe(shadeThenTint.hex)

    expect(() => BoundsSchema.parse({ left: 0, top: 0, width: -10, height: 20 })).toThrow()
    expect(() => QualityProfileSchema.parse({ alignmentMinDriftPt: 10, alignmentMaxDriftPt: 5 })).toThrow()
  })

  it('rejects malformed PPTX packages missing presentation.xml or referenced slide parts', async () => {
    const emptyZip = new JSZip()
    await expect(extractDeckModelFromZip(emptyZip)).rejects.toThrow(/missing required part ppt\/presentation\.xml/i)

    const brokenZip = new JSZip()
    brokenZip.file(
      'ppt/presentation.xml',
      `<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
        <p:sldIdLst><p:sldId id="256" r:id="rId1"/></p:sldIdLst>
      </p:presentation>`,
    )
    brokenZip.file(
      'ppt/_rels/presentation.xml.rels',
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
        <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>
      </Relationships>`,
    )
    await expect(extractDeckModelFromZip(brokenZip)).rejects.toThrow(/no valid <p:sldMasterIdLst> slideMaster entries/i)

    // With valid master/layout but a missing referenced slide part -> throws Missing slide part
    const validBuf = await buildSyntheticPptx({
      slides: [
        {
          shapes: [
            {
              id: '2',
              name: 'T',
              left: 48,
              top: 48,
              width: 200,
              height: 40,
              text: 'Hi',
              fontSizePt: 18,
              fontColorHex: '#000000',
            },
          ],
        },
      ],
    })
    const missingSlideZip = await JSZip.loadAsync(validBuf)
    missingSlideZip.remove('ppt/slides/slide1.xml')
    await expect(extractDeckModelFromZip(missingSlideZip)).rejects.toThrow(/Missing slide part/i)
  })

  it('extracts multi-master duplicate layouts, inherited master txStyles, scaled/rotated groups, clrMapOvr, background_cover, and sparse/unsupported charts from independent raw XML', async () => {
    const NS_P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
    const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
    const NS_C = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
    const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    const NS_RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'

    const zip = new JSZip()
    // Presentation with 2 masters in reverse rId order (rId2 master2 first, rId1 master1 second!)
    zip.file(
      'ppt/presentation.xml',
      `<p:presentation xmlns:p="${NS_P}" xmlns:a="${NS_A}" xmlns:r="${NS_R}">
        <p:sldMasterIdLst>
          <p:sldMasterId id="2147483648" r:id="rId2"/>
          <p:sldMasterId id="2147483649" r:id="rId1"/>
        </p:sldMasterIdLst>
        <p:sldIdLst>
          <p:sldId id="300" r:id="rId3"/>
        </p:sldIdLst>
        <p:sldSz cx="12192000" cy="6858000"/>
      </p:presentation>`,
    )
    zip.file(
      'ppt/_rels/presentation.xml.rels',
      `<Relationships xmlns="${NS_RELS}">
        <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>
        <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster2.xml"/>
        <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide1.xml"/>
      </Relationships>`,
    )

    const theme2Xml = `<a:theme xmlns:a="${NS_A}" name="MasterTwoTheme">
      <a:themeElements>
        <a:clrScheme name="MasterTwoTheme">
          <a:dk1><a:srgbClr val="111827"/></a:dk1><a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
          <a:dk2><a:srgbClr val="374151"/></a:dk2><a:lt2><a:srgbClr val="F3F4F6"/></a:lt2>
          <a:accent1><a:srgbClr val="2563EB"/></a:accent1><a:accent2><a:srgbClr val="10B981"/></a:accent2>
          <a:accent3><a:srgbClr val="F59E0B"/></a:accent3><a:accent4><a:srgbClr val="EF4444"/></a:accent4>
          <a:accent5><a:srgbClr val="8B5CF6"/></a:accent5><a:accent6><a:srgbClr val="EC4899"/></a:accent6>
          <a:hlink><a:srgbClr val="2563EB"/></a:hlink><a:folHlink><a:srgbClr val="7C3AED"/></a:folHlink>
        </a:clrScheme>
        <a:fontScheme name="MasterTwoTheme">
          <a:majorFont><a:latin typeface="Inter"/></a:majorFont>
          <a:minorFont><a:latin typeface="Inter"/></a:minorFont>
        </a:fontScheme>
        <a:fmtScheme name="Fmt">
          <a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>
          <a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>
          <a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
          <a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>
        </a:fmtScheme>
      </a:themeElements>
    </a:theme>`
    zip.file('ppt/theme/theme2.xml', theme2Xml)
    zip.file('ppt/theme/theme1.xml', theme2Xml.replaceAll('MasterTwoTheme', 'MasterOneTheme'))

    const makeMasterXml = (layoutRelId: string, bodySz: number) =>
      `<p:sldMaster xmlns:p="${NS_P}" xmlns:a="${NS_A}" xmlns:r="${NS_R}">
        <p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>
        <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
        <p:sldLayoutIdLst><p:sldLayoutId id="2147483650" r:id="${layoutRelId}"/></p:sldLayoutIdLst>
        <p:txStyles>
          <p:bodyStyle><a:lvl1pPr><a:defRPr sz="${bodySz}"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl1pPr></p:bodyStyle>
        </p:txStyles>
      </p:sldMaster>`

    zip.file('ppt/slideMasters/slideMaster2.xml', makeMasterXml('rId1', 1100))
    zip.file(
      'ppt/slideMasters/_rels/slideMaster2.xml.rels',
      `<Relationships xmlns="${NS_RELS}">
        <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout2.xml"/>
        <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme2.xml"/>
      </Relationships>`,
    )
    zip.file('ppt/slideMasters/slideMaster1.xml', makeMasterXml('rId1', 1800))
    zip.file(
      'ppt/slideMasters/_rels/slideMaster1.xml.rels',
      `<Relationships xmlns="${NS_RELS}">
        <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
        <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
      </Relationships>`,
    )

    const layoutXml = `<p:sldLayout xmlns:p="${NS_P}" xmlns:a="${NS_A}" type="obj">
      <p:cSld name="Content"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree></p:cSld>
    </p:sldLayout>`
    zip.file('ppt/slideLayouts/slideLayout1.xml', layoutXml)
    zip.file(
      'ppt/slideLayouts/_rels/slideLayout1.xml.rels',
      `<Relationships xmlns="${NS_RELS}"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/></Relationships>`,
    )
    zip.file('ppt/slideLayouts/slideLayout2.xml', layoutXml)
    zip.file(
      'ppt/slideLayouts/_rels/slideLayout2.xml.rels',
      `<Relationships xmlns="${NS_RELS}"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster2.xml"/></Relationships>`,
    )

    zip.file(
      'ppt/slides/slide1.xml',
      `<p:sld xmlns:p="${NS_P}" xmlns:a="${NS_A}" xmlns:r="${NS_R}" xmlns:c="${NS_C}">
        <p:cSld>
          <p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>
          <p:spTree>
            <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>
            <p:sp>
              <p:nvSpPr><p:cNvPr id="10" name="CoverRect"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
              <p:spPr>
                <a:xfrm><a:off x="0" y="0"/><a:ext cx="12192000" cy="6858000"/></a:xfrm>
                <a:solidFill><a:srgbClr val="111827"/></a:solidFill>
              </p:spPr>
            </p:sp>
            <p:sp>
              <p:nvSpPr><p:cNvPr id="11" name="InheritedBody"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr>
              <p:spPr><a:xfrm><a:off x="609600" y="609600"/><a:ext cx="5080000" cy="1270000"/></a:xfrm><a:noFill/></p:spPr>
              <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>Inherited 11pt body text</a:t></a:r></a:p></p:txBody>
            </p:sp>
            <p:grpSp>
              <p:nvGrpSpPr><p:cNvPr id="20" name="ScaledGroup"/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
              <p:grpSpPr>
                <a:xfrm>
                  <a:off x="1270000" y="2540000"/><a:ext cx="2540000" cy="1270000"/>
                  <a:chOff x="0" y="0"/><a:chExt cx="1270000" cy="635000"/>
                </a:xfrm>
              </p:grpSpPr>
              <p:sp>
                <p:nvSpPr><p:cNvPr id="21" name="ScaledChild"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
                <p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="635000"/></a:xfrm><a:solidFill><a:srgbClr val="2563EB"/></a:solidFill></p:spPr>
              </p:sp>
            </p:grpSp>
            <p:graphicFrame>
              <p:nvGraphicFramePr><p:cNvPr id="30" name="SparseChart"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
              <p:xfrm><a:off x="6096000" y="2540000"/><a:ext cx="3810000" cy="2540000"/></p:xfrm>
              <a:graphic><a:graphicData><c:chart r:id="rId2"/></a:graphicData></a:graphic>
            </p:graphicFrame>
            <p:graphicFrame>
              <p:nvGraphicFramePr><p:cNvPr id="31" name="SurfaceChart"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
              <p:xfrm><a:off x="6096000" y="609600"/><a:ext cx="3810000" cy="1270000"/></p:xfrm>
              <a:graphic><a:graphicData><c:chart r:id="rId3"/></a:graphicData></a:graphic>
            </p:graphicFrame>
          </p:spTree>
        </p:cSld>
        <p:clrMapOvr><a:overrideClrMapping bg1="dk1" tx1="lt1" bg2="dk2" tx2="lt2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/></p:clrMapOvr>
      </p:sld>`,
    )
    zip.file(
      'ppt/slides/_rels/slide1.xml.rels',
      `<Relationships xmlns="${NS_RELS}">
        <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout2.xml"/>
        <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart1.xml"/>
        <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart2.xml"/>
      </Relationships>`,
    )
    zip.file(
      'ppt/charts/chart1.xml',
      `<c:chartSpace xmlns:c="${NS_C}">
        <c:chart><c:plotArea><c:barChart>
          <c:ser>
            <c:tx><c:v>Rev</c:v></c:tx>
            <c:cat><c:strRef><c:strCache><c:ptCount val="2"/><c:pt idx="0"><c:v>Q1</c:v></c:pt><c:pt idx="1"><c:v>Q2</c:v></c:pt></c:strCache></c:strRef></c:cat>
            <c:val><c:numRef><c:numCache><c:ptCount val="2"/><c:pt idx="0"><c:v>10</c:v></c:pt><c:pt idx="1"><c:v/></c:pt></c:numCache></c:numRef></c:val>
          </c:ser>
        </c:barChart></c:plotArea></c:chart>
      </c:chartSpace>`,
    )
    zip.file(
      'ppt/charts/chart2.xml',
      `<c:chartSpace xmlns:c="${NS_C}"><c:chart><c:plotArea><c:surfaceChart/></c:plotArea></c:chart></c:chartSpace>`,
    )

    const deck = await extractDeckModelFromZip(zip)

    expect(deck.themes[0]!.name).toBe('MasterTwoTheme')
    expect(deck.themes[1]!.name).toBe('MasterOneTheme')
    expect(deck.slides[0]!.id).toBe('sld-300')
    expect(deck.slides[0]!.masterIndex).toBe(0)
    const layoutM0 = deck.layouts.find((l) => l.masterIndex === 0)
    const layoutM1 = deck.layouts.find((l) => l.masterIndex === 1)
    expect(layoutM0?.usedBySlides).toEqual([1])
    expect(layoutM1?.usedBySlides).toBeUndefined()

    expect(deck.slides[0]!.background).toEqual({
      kind: 'solid',
      color: { status: 'resolved', hex: '#111827' },
    })

    const scaledChild = deck.slides[0]!.shapes.find((s) => s.id === '21')!
    expect(scaledChild.bounds).toEqual({ left: 100, top: 200, width: 200, height: 100 })

    const bodyShape = deck.slides[0]!.shapes.find((s) => s.id === '11')!
    expect(bodyShape.text?.paragraphs[0]?.runs[0]?.fontSizePt).toBe(11)
    expect(bodyShape.text?.paragraphs[0]?.runs[0]?.color).toEqual({ status: 'resolved', hex: '#FFFFFF' })

    const sparseChart = deck.slides[0]!.shapes.find((s) => s.id === '30')!
    expect(sparseChart.chart?.series[0]?.values).toEqual([10, null])

    const report = lintDeckModel(deck)

    const bgCover = report.findings.find((f) => f.ruleId === 'background_cover')
    expect(bgCover).toMatchObject({
      ruleId: 'background_cover',
      severity: 'error',
      confidence: 'confirmed',
      slide: 1,
      shapeIds: ['10'],
      measured: 100,
    })

    const floorFinding = report.findings.find((f) => f.ruleId === 'typography_floor')
    expect(floorFinding).toMatchObject({
      ruleId: 'typography_floor',
      severity: 'error',
      confidence: 'confirmed',
      slide: 1,
      shapeIds: ['11'],
      measured: 11,
      threshold: 14,
    })

    const chartErr = report.findings.find((f) => f.ruleId === 'chart_structure' && f.shapeIds.includes('30'))
    expect(chartErr).toMatchObject({ severity: 'error', confidence: 'confirmed' })

    const chartUneval = report.findings.find((f) => f.ruleId === 'chart_structure' && f.shapeIds.includes('31'))
    expect(chartUneval).toMatchObject({ severity: 'info', confidence: 'unevaluated' })

    expect(() => lintDeckModel(deck, undefined, { slides: [99] })).toThrow(/INVALID_SLIDE_SELECTION/)
  })
})
