import { existsSync, readFileSync, realpathSync, renameSync, rmSync, statSync, writeFileSync } from 'node:fs'
import { dirname, extname, join } from 'node:path'
import { DOMParser, XMLSerializer } from '@xmldom/xmldom'
import JSZip from 'jszip'
import { z } from 'zod'
import { resolveOrderedSlidePaths } from '../xml-helpers.ts'
import { type DeckModel, HexColorSchema, normalizeHex } from './deck-model.ts'
import { extractDeckModelFromZip, validateZipLimits } from './offline-extractor.ts'

const NS_P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'

// ---------------------------------------------------------------------------
// Safe offline .pptx deck-level patcher (hideSlide, unhideSlide, theme edits)
// ---------------------------------------------------------------------------

export const DeckPatchOpSchema = z.discriminatedUnion('op', [
  z.object({ op: z.literal('hideSlide'), slide: z.number().int().min(1) }),
  z.object({ op: z.literal('unhideSlide'), slide: z.number().int().min(1) }),
  z.object({
    op: z.literal('setThemeColors'),
    colors: z.record(z.string(), HexColorSchema),
  }),
  z.object({
    op: z.literal('setThemeFonts'),
    major: z.string().min(1).optional(),
    minor: z.string().min(1).optional(),
  }),
])
export type DeckPatchOp = z.infer<typeof DeckPatchOpSchema>

export interface PatchDeckOptions {
  filePath: string
  ops: DeckPatchOp[]
  outputPath?: string
  inPlace?: boolean
  /** Canonical or raw file paths currently open in live PowerPoint bridge connections. */
  activeLiveFilePaths?: string[]
}

export interface PatchDeckResult {
  sourcePath: string
  outputPath: string
  inPlace: boolean
  appliedOps: number
  newRevision: string
  slideCount: number
}

function canonicalPath(p: string): string {
  try {
    return realpathSync(p)
  } catch {
    return p
  }
}

function defaultPatchedPath(sourcePath: string): string {
  const ext = extname(sourcePath) || '.pptx'
  const stem = sourcePath.slice(0, sourcePath.length - ext.length)
  return `${stem}.patched${ext}`
}

export async function patchPptxDeck(options: PatchDeckOptions): Promise<PatchDeckResult> {
  const { filePath, ops, inPlace = false, activeLiveFilePaths = [] } = options
  if (!existsSync(filePath)) {
    throw new Error(`FILE_NOT_FOUND: "${filePath}" does not exist`)
  }
  if (ops.length === 0) {
    throw new Error('INVALID_PATCH: ops array must not be empty')
  }

  const parsedOps = ops.map((o) => DeckPatchOpSchema.parse(o))
  const sourceCanon = canonicalPath(filePath)
  const targetPath = inPlace ? sourceCanon : (options.outputPath ?? defaultPatchedPath(filePath))

  // Guard against mutating a file known to be open on the live bridge
  const liveCanonSet = new Set(activeLiveFilePaths.map((p) => canonicalPath(p)))
  if (inPlace && liveCanonSet.has(sourceCanon)) {
    throw new Error(
      `LIVE_FILE_CONFLICT: "${filePath}" is currently open in live PowerPoint. Close it first or omit inPlace to write a separate patched copy.`,
    )
  }

  const beforeStat = statSync(sourceCanon)
  const rawBytes = readFileSync(sourceCanon)
  const zip = await JSZip.loadAsync(rawBytes)
  await validateZipLimits(zip)

  const parser = new DOMParser()
  const serializer = new XMLSerializer()
  const orderedSlides = await resolveOrderedSlidePaths(zip, parser)

  for (const op of parsedOps) {
    if (op.op === 'hideSlide' || op.op === 'unhideSlide') {
      const entry = orderedSlides[op.slide - 1]
      if (!entry) {
        throw new Error(
          `SLIDE_OUT_OF_RANGE: Slide ${op.slide} does not exist (deck has ${orderedSlides.length} slides)`,
        )
      }
      const f = zip.file(entry.slidePath)
      if (!f) throw new Error(`Missing slide part "${entry.slidePath}"`)
      const doc = parser.parseFromString(await f.async('string'), 'text/xml')
      const sld = doc.getElementsByTagNameNS(NS_P, 'sld')[0]
      if (!sld) throw new Error(`Malformed slide XML in "${entry.slidePath}"`)
      if (op.op === 'hideSlide') {
        sld.setAttribute('show', '0')
      } else {
        sld.removeAttribute('show')
      }
      zip.file(entry.slidePath, serializer.serializeToString(doc))
    } else if (op.op === 'setThemeColors' || op.op === 'setThemeFonts') {
      const themePath = Object.keys(zip.files)
        .filter((p) => /^ppt\/theme\/theme\d+\.xml$/.test(p))
        .sort()[0]
      if (!themePath) throw new Error('THEME_NOT_FOUND: No ppt/theme/themeN.xml found in deck')
      const doc = parser.parseFromString(await zip.file(themePath)!.async('string'), 'text/xml')

      if (op.op === 'setThemeColors') {
        const clrScheme = doc.getElementsByTagNameNS(NS_A, 'clrScheme')[0]
        if (!clrScheme) throw new Error('THEME_MALFORMED: Missing <a:clrScheme>')
        for (const [slot, rawHex] of Object.entries(op.colors)) {
          const hex = normalizeHex(rawHex)
          if (!hex) throw new Error(`Invalid hex color "${rawHex}" for slot "${slot}"`)
          const slotEl = clrScheme.getElementsByTagNameNS(NS_A, slot)[0]
          if (!slotEl) continue
          while (slotEl.firstChild) slotEl.removeChild(slotEl.firstChild)
          const srgb = doc.createElementNS(NS_A, 'a:srgbClr')
          srgb.setAttribute('val', hex.slice(1))
          slotEl.appendChild(srgb)
        }
      } else {
        const fontScheme = doc.getElementsByTagNameNS(NS_A, 'fontScheme')[0]
        if (!fontScheme) throw new Error('THEME_MALFORMED: Missing <a:fontScheme>')
        if (op.major) {
          const latin = fontScheme
            .getElementsByTagNameNS(NS_A, 'majorFont')[0]
            ?.getElementsByTagNameNS(NS_A, 'latin')[0]
          if (latin) latin.setAttribute('typeface', op.major)
        }
        if (op.minor) {
          const latin = fontScheme
            .getElementsByTagNameNS(NS_A, 'minorFont')[0]
            ?.getElementsByTagNameNS(NS_A, 'latin')[0]
          if (latin) latin.setAttribute('typeface', op.minor)
        }
      }
      zip.file(themePath, serializer.serializeToString(doc))
    }
  }

  // Generate & validate the resulting package BEFORE committing to disk
  const outBuf = await zip.generateAsync({ type: 'nodebuffer' })
  const verifyZip = await JSZip.loadAsync(outBuf)
  const verifiedDeck = await extractDeckModelFromZip(verifyZip, { filePath: targetPath, source: 'file' })

  // Check concurrent source modification when replacing in-place
  if (inPlace) {
    const afterStat = statSync(sourceCanon)
    if (afterStat.mtimeMs !== beforeStat.mtimeMs || afterStat.size !== beforeStat.size) {
      throw new Error(
        `SOURCE_MODIFIED_CONCURRENTLY: "${filePath}" changed on disk while patching. Aborted without overwriting.`,
      )
    }
  }

  // Atomic temp-write + rename in target directory (preserves original on any failure)
  const tmpPath = join(dirname(targetPath), `.ppt-patch-${process.pid}-${Date.now()}.tmp`)
  try {
    writeFileSync(tmpPath, outBuf)
    renameSync(tmpPath, targetPath)
  } catch (err) {
    rmSync(tmpPath, { force: true })
    throw err
  }

  return {
    sourcePath: sourceCanon,
    outputPath: targetPath,
    inPlace,
    appliedOps: parsedOps.length,
    newRevision: verifiedDeck.revision,
    slideCount: verifiedDeck.slides.length,
  }
}

// ---------------------------------------------------------------------------
// Local image metadata inspection (zero bytes sent to model context)
// ---------------------------------------------------------------------------

export interface ImageMetadata {
  path: string
  format: 'png' | 'jpeg' | 'webp' | 'svg' | 'unknown'
  bytes: number
  width?: number
  height?: number
  aspectRatio?: number
}

export function inspectLocalImage(filePath: string): ImageMetadata {
  if (!existsSync(filePath)) {
    throw new Error(`IMAGE_NOT_FOUND: "${filePath}"`)
  }
  const buf = readFileSync(filePath)
  const bytes = buf.byteLength

  // PNG
  if (buf.length >= 24 && buf[0] === 0x89 && buf[1] === 0x50 && buf[2] === 0x4e && buf[3] === 0x47) {
    const width = buf.readUInt32BE(16)
    const height = buf.readUInt32BE(20)
    return {
      path: filePath,
      format: 'png',
      bytes,
      width,
      height,
      aspectRatio: Math.round((width / height) * 1000) / 1000,
    }
  }

  // JPEG (scan SOF0/SOF2 markers)
  if (buf.length >= 4 && buf[0] === 0xff && buf[1] === 0xd8) {
    let offset = 2
    while (offset + 9 < buf.length) {
      if (buf[offset] !== 0xff) break
      const marker = buf[offset + 1]!
      if (marker === 0xc0 || marker === 0xc2) {
        const height = buf.readUInt16BE(offset + 5)
        const width = buf.readUInt16BE(offset + 7)
        return {
          path: filePath,
          format: 'jpeg',
          bytes,
          width,
          height,
          aspectRatio: height > 0 ? Math.round((width / height) * 1000) / 1000 : undefined,
        }
      }
      const segLen = buf.readUInt16BE(offset + 2)
      if (segLen < 2) break
      offset += 2 + segLen
    }
    return { path: filePath, format: 'jpeg', bytes }
  }

  // SVG
  const head = buf.subarray(0, Math.min(buf.length, 4096)).toString('utf8')
  if (head.includes('<svg')) {
    const vb = head.match(/viewBox=["'][\d.\s-]+[\s,]+([\d.]+)[\s,]+([\d.]+)["']/)
    const wMatch = head.match(/\bwidth=["']([\d.]+)/)
    const hMatch = head.match(/\bheight=["']([\d.]+)/)
    const width = wMatch ? Number(wMatch[1]) : vb ? Number(vb[1]) : undefined
    const height = hMatch ? Number(hMatch[1]) : vb ? Number(vb[2]) : undefined
    return {
      path: filePath,
      format: 'svg',
      bytes,
      ...(width && height ? { width, height, aspectRatio: Math.round((width / height) * 1000) / 1000 } : {}),
    }
  }

  return { path: filePath, format: 'unknown', bytes }
}

// ---------------------------------------------------------------------------
// Brand Pack Schema & Extractor
// ---------------------------------------------------------------------------

export const BrandPackSchema = z.object({
  name: z.string().min(1),
  version: z.string().default('1.0'),
  tokens: z.object({
    palette: z.array(HexColorSchema).min(1),
    fonts: z.object({
      heading: z.string().min(1),
      body: z.string().min(1),
    }),
    minMarginPt: z.number().min(0).default(36),
    minFontSizePt: z.number().positive().default(14),
  }),
  layoutRoles: z.record(z.string(), z.string()).default({}),
  protectedAssets: z.array(z.string()).default([]),
})
export type BrandPack = z.infer<typeof BrandPackSchema>

export function extractBrandPackFromDeck(deck: DeckModel, name?: string): BrandPack {
  const palette = [...new Set(Object.values(deck.theme.colors))]
  const layoutRoles: Record<string, string> = {}
  for (const layout of deck.layouts) {
    if (layout.type) layoutRoles[layout.type] = layout.name
  }
  return BrandPackSchema.parse({
    name: name ?? deck.theme.name,
    tokens: {
      palette,
      fonts: {
        heading: deck.theme.fonts.major,
        body: deck.theme.fonts.minor,
      },
    },
    layoutRoles,
  })
}
