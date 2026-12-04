import { existsSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { afterEach, describe, expect, it } from 'vitest'
import { buildSyntheticPptx, extractDeckModelFromFile } from './offline-extractor.ts'
import { extractBrandPackFromDeck, inspectLocalImage, patchPptxDeck } from './patcher.ts'
import { clearRenderCache, detectLibreOfficeVersion, isValidPngBuffer, renderOfflinePptx } from './renderer.ts'

const tempDirs: string[] = []
function makeTempDir(): string {
  const dir = mkdtempSync(join(tmpdir(), 'ppt-v2-rp-'))
  tempDirs.push(dir)
  return dir
}

afterEach(() => {
  while (tempDirs.length > 0) {
    rmSync(tempDirs.pop()!, { recursive: true, force: true })
  }
})

describe('v2 safe offline patcher, image inspector, and brand pack', () => {
  it('patches slide visibility and theme colors to a separate file by default and preserves source', async () => {
    const dir = makeTempDir()
    const srcPath = join(dir, 'deck.pptx')
    const buf = await buildSyntheticPptx({
      theme: { name: 'Blue', colors: { accent1: '#1D4ED8', dk1: '#0F172A', lt1: '#FFFFFF' } },
      slides: [
        {
          shapes: [
            { id: '2', name: 'Title', left: 48, top: 48, width: 800, height: 60, text: 'Slide 1', fontSizePt: 28 },
          ],
        },
        {
          shapes: [
            { id: '3', name: 'Title 2', left: 48, top: 48, width: 800, height: 60, text: 'Slide 2', fontSizePt: 28 },
          ],
        },
      ],
    })
    writeFileSync(srcPath, buf)

    const result = await patchPptxDeck({
      filePath: srcPath,
      ops: [
        { op: 'hideSlide', slide: 2 },
        { op: 'setThemeColors', colors: { accent1: '#DC2626' } },
        { op: 'setThemeFonts', major: 'DejaVu Sans', minor: 'DejaVu Sans' },
      ],
    })

    expect(result.inPlace).toBe(false)
    expect(result.outputPath).toBe(join(dir, 'deck.patched.pptx'))
    expect(result.appliedOps).toBe(3)

    // Source must remain untouched
    const srcDeck = await extractDeckModelFromFile(srcPath)
    expect(srcDeck.slides[1]!.hidden).toBe(false)
    expect(srcDeck.theme.colors.accent1).toBe('#1D4ED8')

    // Patched copy must have hidden slide 2 + new theme
    const patchedDeck = await extractDeckModelFromFile(result.outputPath)
    expect(patchedDeck.slides[1]!.hidden).toBe(true)
    expect(patchedDeck.theme.colors.accent1).toBe('#DC2626')
    expect(patchedDeck.theme.fonts.major).toBe('DejaVu Sans')

    // Extract brand pack from patched deck
    const brand = extractBrandPackFromDeck(patchedDeck, 'Acme Brand')
    expect(brand.name).toBe('Acme Brand')
    expect(brand.tokens.palette).toContain('#DC2626')
    expect(brand.tokens.fonts.heading).toBe('DejaVu Sans')
  })

  it('refuses in-place patch when canonical path is open on the live bridge', async () => {
    const dir = makeTempDir()
    const srcPath = join(dir, 'live.pptx')
    writeFileSync(
      srcPath,
      await buildSyntheticPptx({
        slides: [{ shapes: [{ id: '2', name: 'T', left: 48, top: 48, width: 400, height: 50, text: 'Hi' }] }],
      }),
    )

    await expect(
      patchPptxDeck({
        filePath: srcPath,
        inPlace: true,
        activeLiveFilePaths: [srcPath],
        ops: [{ op: 'hideSlide', slide: 1 }],
      }),
    ).rejects.toThrow(/LIVE_FILE_CONFLICT/)
  })

  it('inspects SVG image dimensions without leaking bytes', () => {
    const dir = makeTempDir()
    const svgPath = join(dir, 'icon.svg')
    writeFileSync(
      svgPath,
      '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 64 32"><rect width="64" height="32"/></svg>',
    )
    const meta = inspectLocalImage(svgPath)
    expect(meta.format).toBe('svg')
    expect(meta.width).toBe(64)
    expect(meta.height).toBe(32)
    expect(meta.aspectRatio).toBe(2)
  })
})

describe('v2 LibreOffice offline renderer + composite cache invalidation', () => {
  it('renders real PNGs via LibreOffice, hits cache on repeat, generates annotated SVG, and invalidates on theme change', async () => {
    const loVersion = await detectLibreOfficeVersion()
    if (!loVersion) {
      // Skip cleanly on environments without LibreOffice (e.g., minimal CI without soffice)
      return
    }

    const dir = makeTempDir()
    const cacheDir = join(dir, 'render-cache')
    const deckPath = join(dir, 'render-test.pptx')
    writeFileSync(
      deckPath,
      await buildSyntheticPptx({
        theme: { name: 'Blue', colors: { dk1: '#0F172A', lt1: '#FFFFFF', accent1: '#1D4ED8' } },
        slides: [
          {
            backgroundHex: '#FFFFFF',
            shapes: [
              {
                id: '2',
                name: 'Hero Title',
                left: 48,
                top: 48,
                width: 864,
                height: 70,
                text: 'PowerPoint MCP v2 E2E',
                fontFamily: 'Liberation Sans',
                fontSizePt: 36,
                fontColorHex: '#0F172A',
                bold: true,
              },
              {
                id: '3',
                name: 'Accent Card',
                left: 48,
                top: 150,
                width: 400,
                height: 220,
                fillHex: '#1D4ED8',
                text: 'Rendered by LibreOffice',
                fontFamily: 'Liberation Sans',
                fontSizePt: 20,
                fontColorHex: '#FFFFFF',
              },
            ],
          },
        ],
      }),
    )

    const deck1 = await extractDeckModelFromFile(deckPath)
    const first = await renderOfflinePptx(deckPath, deck1, { outDir: cacheDir, dpi: 96, annotate: true })
    expect(first).toHaveLength(1)
    expect(first[0]!.cached).toBe(false)
    expect(first[0]!.width).toBeGreaterThan(200)
    expect(first[0]!.height).toBeGreaterThan(100)
    expect(existsSync(first[0]!.path)).toBe(true)
    expect(isValidPngBuffer(readFileSync(first[0]!.path))).toBe(true)
    expect(first[0]!.annotatedPath).toBeDefined()
    const svgText = readFileSync(first[0]!.annotatedPath!, 'utf8')
    expect(svgText).toContain('#2 Hero Title')
    expect(svgText).toContain('#3 Accent Card')

    // Inspect rendered PNG metadata via inspectLocalImage
    const pngMeta = inspectLocalImage(first[0]!.path)
    expect(pngMeta.format).toBe('png')
    expect(pngMeta.width).toBe(first[0]!.width)

    // Second call with unchanged deck hits cache
    const second = await renderOfflinePptx(deckPath, deck1, { outDir: cacheDir, dpi: 96, annotate: true })
    expect(second[0]!.cached).toBe(true)
    expect(second[0]!.cacheKey).toBe(first[0]!.cacheKey)

    // Mutate theme color via patchPptxDeck -> composite hash MUST invalidate cache!
    const patched = await patchPptxDeck({
      filePath: deckPath,
      ops: [{ op: 'setThemeColors', colors: { lt1: '#0F172A', accent1: '#DC2626' } }],
    })
    const deck2 = await extractDeckModelFromFile(patched.outputPath)
    const third = await renderOfflinePptx(patched.outputPath, deck2, { outDir: cacheDir, dpi: 96, annotate: false })
    expect(third[0]!.cached).toBe(false)
    expect(third[0]!.cacheKey).not.toBe(first[0]!.cacheKey)

    // Clear cache cleans up all cached renders
    const cleared = clearRenderCache(cacheDir)
    expect(cleared.removed).toBeGreaterThanOrEqual(2)
  }, 30_000)
})
