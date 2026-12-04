import { existsSync, mkdtempSync, readFileSync, rmSync, statSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { deflateSync } from 'node:zlib'
import { afterEach, describe, expect, it } from 'vitest'
import { buildSyntheticPptx, extractDeckModelFromFile } from './offline-extractor.ts'
import { extractBrandPackFromDeck, inspectLocalImage, patchPptxDeck } from './patcher.ts'
import {
  clearRenderCache,
  detectLibreOfficeVersion,
  isValidPngBuffer,
  pruneRenderCache,
  readPngDimensions,
  renderLiveSlides,
  renderOfflinePptx,
} from './renderer.ts'

const tempDirs: string[] = []
function makeTempDir(prefix: string): string {
  const dir = mkdtempSync(join(tmpdir(), prefix))
  tempDirs.push(dir)
  return dir
}

afterEach(() => {
  while (tempDirs.length > 0) {
    rmSync(tempDirs.pop()!, { recursive: true, force: true })
  }
})

function pngChunk(type: string, data: Buffer): Buffer {
  const len = Buffer.alloc(4)
  len.writeUInt32BE(data.length, 0)
  const typeAndData = Buffer.concat([Buffer.from(type, 'ascii'), data])
  let crc = 0xffffffff
  for (let i = 0; i < typeAndData.length; i++) {
    crc ^= typeAndData[i]!
    for (let k = 0; k < 8; k++) {
      crc = crc & 1 ? 0xedb88320 ^ (crc >>> 1) : crc >>> 1
    }
  }
  const crcBuf = Buffer.alloc(4)
  crcBuf.writeUInt32BE((crc ^ 0xffffffff) >>> 0, 0)
  return Buffer.concat([len, typeAndData, crcBuf])
}

/** Build a real, CRC-32 + zlib-decodable PNG buffer of size width x height. */
function makeMinimalValidPng(width = 1, height = 1): Buffer {
  const sig = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])
  const ihdrData = Buffer.alloc(13)
  ihdrData.writeUInt32BE(width, 0)
  ihdrData.writeUInt32BE(height, 4)
  ihdrData[8] = 8 // bit depth
  ihdrData[9] = 2 // RGB
  // Raw scanlines: 1 filter byte + 3*width bytes per row
  const rawScanlines = Buffer.alloc(height * (1 + width * 3))
  const idatData = deflateSync(rawScanlines)
  return Buffer.concat([sig, pngChunk('IHDR', ihdrData), pngChunk('IDAT', idatData), pngChunk('IEND', Buffer.alloc(0))])
}

/** Build a minimal valid lossless WebP (VP8L) buffer with given width & height. */
function makeMinimalWebp(width: number, height: number): Buffer {
  const bits = ((width - 1) & 0x3fff) | (((height - 1) & 0x3fff) << 14)
  const buf = Buffer.alloc(26)
  buf.write('RIFF', 0, 'ascii')
  buf.writeUInt32LE(18, 4)
  buf.write('WEBP', 8, 'ascii')
  buf.write('VP8L', 12, 'ascii')
  buf.writeUInt32LE(5, 16)
  buf[20] = 0x2f
  buf.writeUInt32LE(bits, 21)
  return buf
}

describe('v2 offline patcher, image inspector, and brand pack', () => {
  it('patches hideSlide/unhideSlide and theme edits safely, enforces overwrite & live-conflict guards, and handles extensionless paths', async () => {
    const dir = makeTempDir('ppt-patcher-test-')
    const srcPath = join(dir, 'deck.pptx')
    const buf = await buildSyntheticPptx({
      theme: { name: 'Initial', colors: { accent1: '#2563EB', lt1: '#FFFFFF', dk1: '#0F172A' } },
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
              text: 'Slide One',
              fontSizePt: 28,
              fontColorHex: '#0F172A',
            },
          ],
        },
        {
          shapes: [
            {
              id: '3',
              name: 'Title 2',
              left: 48,
              top: 48,
              width: 800,
              height: 60,
              text: 'Slide Two',
              fontSizePt: 28,
              fontColorHex: '#0F172A',
            },
          ],
        },
      ],
    })
    writeFileSync(srcPath, buf)

    // P0-01: Refuses outputPath resolving to source without explicit inPlace: true
    await expect(
      patchPptxDeck({
        filePath: srcPath,
        outputPath: srcPath,
        ops: [{ op: 'hideSlide', slide: 2 }],
      }),
    ).rejects.toThrow(/OVERWRITE_REQUIRES_IN_PLACE/)

    // P0-01: Refuses writing to ANY destination currently open on live bridge (even when inPlace: false!)
    const otherOpenPath = join(dir, 'open-in-ppt.pptx')
    writeFileSync(otherOpenPath, buf)
    await expect(
      patchPptxDeck({
        filePath: srcPath,
        outputPath: otherOpenPath,
        overwriteExisting: true,
        activeLiveFilePaths: [otherOpenPath],
        ops: [{ op: 'hideSlide', slide: 2 }],
      }),
    ).rejects.toThrow(/LIVE_FILE_CONFLICT/)

    // P0-01: Refuses clobbering pre-existing unrelated outputPath unless overwriteExisting: true
    await expect(
      patchPptxDeck({
        filePath: srcPath,
        outputPath: otherOpenPath,
        ops: [{ op: 'hideSlide', slide: 2 }],
      }),
    ).rejects.toThrow(/DESTINATION_EXISTS/)

    // P1-14: Rejects invalid theme color slots instead of silently skipping
    await expect(
      patchPptxDeck({
        filePath: srcPath,
        ops: [{ op: 'setThemeColors', colors: { notASlot: '#FF0000' } }],
      }),
    ).rejects.toThrow()

    // Default writes <stem>.patched.pptx and leaves source untouched
    const res = await patchPptxDeck({
      filePath: srcPath,
      ops: [
        { op: 'hideSlide', slide: 2 },
        { op: 'setThemeColors', colors: { accent1: '#DC2626' } },
        { op: 'setThemeFonts', major: 'Georgia', minor: 'Verdana' },
      ],
    })
    expect(res.inPlace).toBe(false)
    expect(res.outputPath).toBe(join(dir, 'deck.patched.pptx'))
    expect(existsSync(res.outputPath)).toBe(true)

    const origModel = await extractDeckModelFromFile(srcPath)
    const patchedModel = await extractDeckModelFromFile(res.outputPath)
    expect(origModel.slides[1]!.hidden).toBe(false)
    expect(patchedModel.slides[1]!.hidden).toBe(true)
    expect(patchedModel.theme.colors.accent1).toBe('#DC2626')
    expect(patchedModel.theme.fonts.major).toBe('Georgia')
    expect(patchedModel.theme.fonts.minor).toBe('Verdana')
    expect(patchedModel.revision).not.toBe(origModel.revision)

    // P2-09: Extensionless input produces `<path>.patched.pptx`
    const extlessSrc = join(dir, 'deck_no_ext')
    writeFileSync(extlessSrc, buf)
    const extlessRes = await patchPptxDeck({
      filePath: extlessSrc,
      ops: [{ op: 'hideSlide', slide: 1 }],
    })
    expect(extlessRes.outputPath).toBe(join(dir, 'deck_no_ext.patched.pptx'))

    // Refuses in-place overwrite when file is open on live bridge
    await expect(
      patchPptxDeck({
        filePath: srcPath,
        inPlace: true,
        activeLiveFilePaths: [srcPath],
        ops: [{ op: 'hideSlide', slide: 1 }],
      }),
    ).rejects.toThrow(/LIVE_FILE_CONFLICT/)

    // Brand pack extraction from deck
    const brand = extractBrandPackFromDeck(patchedModel, 'Acme Corp')
    expect(brand.name).toBe('Acme Corp')
    expect(brand.tokens.fonts.heading).toBe('Georgia')
    expect(brand.tokens.palette).toContain('#DC2626')
  })

  it('inspects PNG, WebP, and SVG local image metadata accurately without loading pixels into context', () => {
    const dir = makeTempDir('ppt-img-test-')
    const pngPath = join(dir, 'logo.png')
    writeFileSync(pngPath, makeMinimalValidPng(320, 160))

    const svgPath = join(dir, 'icon.svg')
    writeFileSync(svgPath, '<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 240 120"><rect/></svg>')

    const webpPath = join(dir, 'hero.webp')
    writeFileSync(webpPath, makeMinimalWebp(640, 360))

    const fakePngPath = join(dir, 'corrupt.png')
    writeFileSync(
      fakePngPath,
      Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0]),
    )

    const pngMeta = inspectLocalImage(pngPath)
    expect(pngMeta.format).toBe('png')
    expect(pngMeta.width).toBe(320)
    expect(pngMeta.height).toBe(160)
    expect(pngMeta.aspectRatio).toBe(2)

    const svgMeta = inspectLocalImage(svgPath)
    expect(svgMeta.format).toBe('svg')
    expect(svgMeta.width).toBe(240)
    expect(svgMeta.height).toBe(120)

    const webpMeta = inspectLocalImage(webpPath)
    expect(webpMeta.format).toBe('webp')
    expect(webpMeta.width).toBe(640)
    expect(webpMeta.height).toBe(360)

    const fakeMeta = inspectLocalImage(fakePngPath)
    expect(fakeMeta.format).toBe('unknown')
  })
})

describe('v2 renderer, cache safety, hidden-slide mapping, and isolated theme invalidation', () => {
  it('refuses clearing/pruning non-cache user directories and never deletes unrelated files', () => {
    const userDir = makeTempDir('ppt-user-docs-')
    const importantDoc = join(userDir, 'important.txt')
    writeFileSync(importantDoc, 'do not delete me')

    expect(() => clearRenderCache(userDir)).toThrow(/UNSAFE_CACHE_DIR/)
    expect(() => pruneRenderCache(userDir)).toThrow(/UNSAFE_CACHE_DIR/)
    expect(existsSync(importantDoc)).toBe(true)
  })

  it('rejects corrupt PNGs and mid-capture revision changes in renderLiveSlides without polluting cache', async () => {
    const dir = makeTempDir('ppt-live-render-')
    const pptxPath = join(dir, 'deck.pptx')
    writeFileSync(
      pptxPath,
      await buildSyntheticPptx({
        slides: [
          {
            shapes: [
              {
                id: '2',
                name: 'T',
                left: 48,
                top: 48,
                width: 400,
                height: 60,
                text: 'Hi',
                fontSizePt: 24,
                fontColorHex: '#0F172A',
              },
            ],
          },
        ],
      }),
    )
    const deck = await extractDeckModelFromFile(pptxPath)
    const cacheDir = join(dir, 'cache')

    // Corrupt PNG (including bad CRC / missing IDAT) must throw INVALID_PNG_CAPTURE
    await expect(
      renderLiveSlides(deck, async () => Buffer.from('not-a-png').toString('base64'), {
        outDir: cacheDir,
        getCurrentRevision: () => deck.revision,
      }),
    ).rejects.toThrow(/INVALID_PNG_CAPTURE/)

    // Revision change mid-capture must throw REVISION_CHANGED_DURING_RENDER
    let calls = 0
    await expect(
      renderLiveSlides(deck, async () => makeMinimalValidPng(16, 9).toString('base64'), {
        outDir: cacheDir,
        getCurrentRevision: () => (calls++ === 0 ? deck.revision : 'mutated-rev'),
      }),
    ).rejects.toThrow(/REVISION_CHANGED_DURING_RENDER/)

    // Valid PNG succeeds and hits cache on second call
    const r1 = await renderLiveSlides(deck, async () => makeMinimalValidPng(16, 9).toString('base64'), {
      outDir: cacheDir,
      getCurrentRevision: () => deck.revision,
    })
    expect(r1[0]!.cached).toBe(false)
    expect(r1[0]!.width).toBe(16)
    const r2 = await renderLiveSlides(
      deck,
      async () => {
        throw new Error('Should not re-capture on cache hit')
      },
      { outDir: cacheDir, getCurrentRevision: () => deck.revision },
    )
    expect(r2[0]!.cached).toBe(true)
  })

  it('renders real PNGs via LibreOffice with exact width, hidden-slide 1:1 mapping, and isolated theme invalidation', async () => {
    // Ring-1 prerequisite: FAIL (never silently skip) if LibreOffice is missing
    const loVer = await detectLibreOfficeVersion()
    expect(loVer, 'LibreOffice (`soffice`) must be installed for Ring-1 rendering tests').toBeTruthy()

    const dir = makeTempDir('ppt-render-test-')
    const cacheDir = join(dir, 'cache')
    const pptxPath = join(dir, 'render-me.pptx')

    // 3-slide deck with slide 2 HIDDEN, slide 1 white bg, slide 3 dark blue bg
    const buf = await buildSyntheticPptx({
      theme: {
        name: 'Render Theme',
        colors: { lt1: '#FFFFFF', dk1: '#0F172A', accent1: '#2563EB' },
      },
      slides: [
        {
          shapes: [
            {
              id: '2',
              name: 'Hero Title',
              left: 60,
              top: 120,
              width: 840,
              height: 80,
              fillHex: '#2563EB',
              text: 'Slide One Visible',
              fontSizePt: 36,
              fontColorHex: '#FFFFFF',
              bold: true,
            },
          ],
        },
        {
          hidden: true,
          backgroundHex: '#FDE047',
          shapes: [
            {
              id: '3',
              name: 'Hidden Slide Title',
              left: 60,
              top: 120,
              width: 840,
              height: 80,
              text: 'Slide Two Hidden',
              fontSizePt: 32,
              fontColorHex: '#0F172A',
            },
          ],
        },
        {
          backgroundHex: '#0F172A',
          shapes: [
            {
              id: '4',
              name: 'Slide Three Title',
              left: 60,
              top: 120,
              width: 840,
              height: 80,
              text: 'Slide Three Visible',
              fontSizePt: 36,
              fontColorHex: '#FFFFFF',
            },
          ],
        },
      ],
    })
    writeFileSync(pptxPath, buf)

    const deck = await extractDeckModelFromFile(pptxPath)
    expect(deck.slides[1]!.hidden).toBe(true)

    // Render all 3 slides with explicit width=960, annotate=false
    const first = await renderOfflinePptx(pptxPath, deck, { outDir: cacheDir, width: 960, annotate: false })
    expect(first).toHaveLength(3)
    expect(first[0]!.cached).toBe(false)
    expect(first[0]!.width).toBe(960)
    expect(first[1]!.slide).toBe(2)
    expect(first[2]!.slide).toBe(3)

    // Verify all 3 PNGs are valid and visually distinct (proving slide 3 did NOT shift onto hidden slide 2)
    const png1Before = readFileSync(first[0]!.path)
    const png2 = readFileSync(first[1]!.path)
    const png3 = readFileSync(first[2]!.path)
    expect(isValidPngBuffer(png1Before)).toBe(true)
    expect(readPngDimensions(png1Before).width).toBe(960)
    expect(png1Before.equals(png2)).toBe(false)
    expect(png2.equals(png3)).toBe(false)
    expect(png1Before.equals(png3)).toBe(false)

    // Verify cache dir permissions are 0700 on POSIX
    if (process.platform !== 'win32') {
      expect(statSync(cacheDir).mode & 0o777).toBe(0o700)
    }

    // Second render with identical options MUST hit cache
    const second = await renderOfflinePptx(pptxPath, deck, { outDir: cacheDir, width: 960, annotate: false })
    expect(second.every((s) => s.cached)).toBe(true)
    expect(second[0]!.cacheKey).toBe(first[0]!.cacheKey)

    // Annotated render creates valid SVG overlay referencing shape IDs
    const annotated = await renderOfflinePptx(pptxPath, deck, {
      outDir: cacheDir,
      slides: [1],
      width: 960,
      annotate: true,
    })
    expect(annotated[0]!.annotatedPath).toBeDefined()
    const svgText = readFileSync(annotated[0]!.annotatedPath!, 'utf8')
    expect(svgText).toContain('#2 Hero Title')

    // Isolated theme invalidation test: keep IDENTICAL render options (width=960, annotate=false)
    // and change ONLY the theme background color lt1 (#FFFFFF -> #1E3A8A)
    const patched = await patchPptxDeck({
      filePath: pptxPath,
      ops: [{ op: 'setThemeColors', colors: { lt1: '#1E3A8A' } }],
    })
    const patchedDeck = await extractDeckModelFromFile(patched.outputPath)
    const afterThemePatch = await renderOfflinePptx(patched.outputPath, patchedDeck, {
      outDir: cacheDir,
      slides: [1],
      width: 960,
      annotate: false,
    })
    expect(afterThemePatch[0]!.cached).toBe(false)
    expect(afterThemePatch[0]!.cacheKey).not.toBe(first[0]!.cacheKey)

    // Verify rendered PNG bytes actually changed visually after theme patch!
    const png1After = readFileSync(afterThemePatch[0]!.path)
    expect(png1After.equals(png1Before)).toBe(false)

    // Verify clearRenderCache removes ONLY renderer artifacts, preserving an unrelated user note if present
    const strayFile = join(cacheDir, 'keep-me.txt')
    writeFileSync(strayFile, 'safe')
    const cleared = clearRenderCache(cacheDir)
    expect(cleared.removed).toBeGreaterThan(0)
    expect(existsSync(strayFile)).toBe(true)
  }, 30_000)
})
