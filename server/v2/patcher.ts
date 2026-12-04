import { randomUUID } from 'node:crypto'
import {
  closeSync,
  constants,
  existsSync,
  linkSync,
  lstatSync,
  openSync,
  readFileSync,
  realpathSync,
  renameSync,
  rmSync,
  statSync,
  writeSync,
} from 'node:fs'
import { basename, dirname, extname, join, resolve } from 'node:path'
import { DOMParser, XMLSerializer } from '@xmldom/xmldom'
import JSZip from 'jszip'
import { z } from 'zod'
import { resolveOrderedSlidePaths } from '../xml-helpers.ts'
import { type DeckModel, HexColorSchema, normalizeHex } from './deck-model.ts'
import { extractDeckModelFromZip, validateZipLimits } from './offline-extractor.ts'

const NS_P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const NS_RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const REL_TYPE_MASTER = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster'
const REL_TYPE_THEME = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme'

export const VALID_THEME_COLOR_SLOTS = [
  'dk1',
  'lt1',
  'dk2',
  'lt2',
  'accent1',
  'accent2',
  'accent3',
  'accent4',
  'accent5',
  'accent6',
  'hlink',
  'folHlink',
] as const

export const ThemeColorSlotSchema = z.enum(VALID_THEME_COLOR_SLOTS)

// ---------------------------------------------------------------------------
// Safe offline .pptx deck-level patcher (hideSlide, unhideSlide, theme edits)
// ---------------------------------------------------------------------------

export const DeckPatchOpSchema = z.discriminatedUnion('op', [
  z.object({ op: z.literal('hideSlide'), slide: z.number().int().min(1) }),
  z.object({ op: z.literal('unhideSlide'), slide: z.number().int().min(1) }),
  z.object({
    op: z.literal('setThemeColors'),
    masterIndex: z.number().int().min(0).default(0),
    colors: z
      .record(z.string(), HexColorSchema)
      .refine((rec) => Object.keys(rec).length > 0, 'setThemeColors requires at least one color slot')
      .refine(
        (rec) => Object.keys(rec).every((k) => (VALID_THEME_COLOR_SLOTS as readonly string[]).includes(k)),
        `setThemeColors keys must be valid OOXML color slots (${VALID_THEME_COLOR_SLOTS.join(', ')})`,
      ),
  }),
  z.object({
    op: z.literal('setThemeFonts'),
    masterIndex: z.number().int().min(0).default(0),
    major: z.string().min(1).optional(),
    minor: z.string().min(1).optional(),
  }),
])
export type DeckPatchOp = z.infer<typeof DeckPatchOpSchema>
export type DeckPatchOpInput = z.input<typeof DeckPatchOpSchema>

export interface PatchDeckOptions {
  filePath: string
  ops: DeckPatchOpInput[]
  outputPath?: string
  inPlace?: boolean
  /** Explicitly allow replacing a different pre-existing outputPath (default false). */
  overwriteExisting?: boolean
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

function canonicalExistingPath(p: string): string {
  return realpathSync(resolve(p))
}

function canonicalTargetPath(p: string): string {
  const abs = resolve(p)
  if (existsSync(abs)) {
    return realpathSync(abs)
  }
  const parent = dirname(abs)
  if (!existsSync(parent)) {
    throw new Error(`OUTPUT_DIR_NOT_FOUND: Destination directory "${parent}" does not exist`)
  }
  return join(realpathSync(parent), basename(abs))
}

function defaultPatchedPath(sourcePath: string): string {
  const ext = extname(sourcePath)
  if (!ext) {
    return `${sourcePath}.patched.pptx`
  }
  const stem = sourcePath.slice(0, sourcePath.length - ext.length)
  return `${stem}.patched${ext}`
}

function normalizeRelTarget(basePartPath: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1)
  const dir = basePartPath.split('/').slice(0, -1)
  for (const seg of target.split('/')) {
    if (seg === '' || seg === '.') continue
    if (seg === '..') dir.pop()
    else dir.push(seg)
  }
  return dir.join('/')
}

function relsPathFor(partPath: string): string {
  const idx = partPath.lastIndexOf('/')
  if (idx === -1) return `_rels/${partPath}.rels`
  return `${partPath.slice(0, idx)}/_rels/${partPath.slice(idx + 1)}.rels`
}

async function resolveThemePathForMaster(zip: JSZip, masterIndex: number, parser: DOMParser): Promise<string> {
  const presXml = await zip.file('ppt/presentation.xml')?.async('string')
  if (!presXml) throw new Error('THEME_NOT_FOUND: Missing ppt/presentation.xml')
  const presDoc = parser.parseFromString(presXml, 'text/xml')

  const presRelsXml = await zip.file(relsPathFor('ppt/presentation.xml'))?.async('string')
  const presRelMap = new Map<string, { type: string; target: string }>()
  if (presRelsXml) {
    const rDoc = parser.parseFromString(presRelsXml, 'text/xml')
    const rels = rDoc.getElementsByTagNameNS(NS_RELS, 'Relationship')
    for (let i = 0; i < rels.length; i++) {
      const id = rels[i]!.getAttribute('Id') ?? ''
      const type = rels[i]!.getAttribute('Type') ?? ''
      const target = rels[i]!.getAttribute('Target') ?? ''
      if (id && target) presRelMap.set(id, { type, target: normalizeRelTarget('ppt/presentation.xml', target) })
    }
  }

  const orderedMasters: string[] = []
  const masterIdLst = presDoc.getElementsByTagNameNS(NS_P, 'sldMasterIdLst')[0]
  if (masterIdLst) {
    const ids = masterIdLst.getElementsByTagNameNS(NS_P, 'sldMasterId')
    for (let i = 0; i < ids.length; i++) {
      const rId = ids[i]!.getAttributeNS(NS_R, 'id') ?? ids[i]!.getAttribute('r:id') ?? ''
      const rel = presRelMap.get(rId)
      if (rel && rel.type === REL_TYPE_MASTER) orderedMasters.push(rel.target)
    }
  }

  const masterPath = orderedMasters[masterIndex]
  if (!masterPath) {
    throw new Error(
      `MASTER_OUT_OF_RANGE: Slide master index ${masterIndex} not found (deck has ${orderedMasters.length} master(s))`,
    )
  }

  const mRelsXml = await zip.file(relsPathFor(masterPath))?.async('string')
  if (!mRelsXml) throw new Error(`THEME_NOT_FOUND: Missing relationships for master "${masterPath}"`)
  const mRelsDoc = parser.parseFromString(mRelsXml, 'text/xml')
  const mRels = mRelsDoc.getElementsByTagNameNS(NS_RELS, 'Relationship')
  for (let i = 0; i < mRels.length; i++) {
    if (mRels[i]!.getAttribute('Type') === REL_TYPE_THEME) {
      const target = mRels[i]!.getAttribute('Target') ?? ''
      const themePath = normalizeRelTarget(masterPath, target)
      if (zip.file(themePath)) return themePath
    }
  }
  throw new Error(`THEME_NOT_FOUND: Master "${masterPath}" has no valid theme relationship`)
}

function writeTempFileExclusive(tmpPath: string, data: Buffer, mode: number): void {
  const fd = openSync(tmpPath, constants.O_CREAT | constants.O_EXCL | constants.O_WRONLY, mode)
  try {
    let offset = 0
    while (offset < data.byteLength) {
      const written = writeSync(fd, data, offset, data.byteLength - offset)
      if (written <= 0) throw new Error('Short write while creating temp patch file')
      offset += written
    }
  } finally {
    closeSync(fd)
  }
}

export async function patchPptxDeck(options: PatchDeckOptions): Promise<PatchDeckResult> {
  const { filePath, ops, inPlace = false, overwriteExisting = false, activeLiveFilePaths = [] } = options
  if (!existsSync(filePath)) {
    throw new Error(`FILE_NOT_FOUND: "${filePath}" does not exist`)
  }
  if (ops.length === 0) {
    throw new Error('INVALID_PATCH: ops array must not be empty')
  }

  const parsedOps = ops.map((o) => DeckPatchOpSchema.parse(o))
  for (const op of parsedOps) {
    if (op.op === 'setThemeFonts' && !op.major && !op.minor) {
      throw new Error('INVALID_PATCH: setThemeFonts requires major and/or minor font family')
    }
  }

  const sourceCanon = canonicalExistingPath(filePath)
  const rawTarget = inPlace ? sourceCanon : (options.outputPath ?? defaultPatchedPath(filePath))
  const targetCanon = canonicalTargetPath(rawTarget)
  const replacesSource = targetCanon === sourceCanon

  // P0-01: Never overwrite the source unless `inPlace: true` was explicitly authorized
  if (replacesSource && !inPlace) {
    throw new Error(
      `OVERWRITE_REQUIRES_IN_PLACE: Effective destination "${targetCanon}" resolves to the source file "${sourceCanon}". Set inPlace: true explicitly to overwrite the source.`,
    )
  }

  // P0-01: Check live PowerPoint conflict for EVERY destination (inPlace or separate outputPath)
  const liveCanonSet = new Set<string>()
  for (const p of activeLiveFilePaths) {
    try {
      liveCanonSet.add(canonicalExistingPath(p))
    } catch {
      liveCanonSet.add(resolve(p))
    }
  }
  if (liveCanonSet.has(targetCanon)) {
    throw new Error(
      `LIVE_FILE_CONFLICT: Destination "${targetCanon}" is currently open in live PowerPoint. Close it first or write to a different outputPath.`,
    )
  }

  // P0-01: Refuse to clobber an unrelated pre-existing file unless overwriteExisting: true
  if (!replacesSource && existsSync(targetCanon) && !overwriteExisting) {
    throw new Error(
      `DESTINATION_EXISTS: Output file "${targetCanon}" already exists. Pass overwriteExisting: true or choose a different outputPath.`,
    )
  }

  const beforeStat = statSync(sourceCanon)
  if (beforeStat.size > 100 * 1024 * 1024) {
    throw new Error(`PPTX_TOO_LARGE: "${filePath}" exceeds 100 MiB size limit`)
  }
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
      const themePath = await resolveThemePathForMaster(zip, op.masterIndex, parser)
      const doc = parser.parseFromString(await zip.file(themePath)!.async('string'), 'text/xml')

      if (op.op === 'setThemeColors') {
        const clrScheme = doc.getElementsByTagNameNS(NS_A, 'clrScheme')[0]
        if (!clrScheme) throw new Error('THEME_MALFORMED: Missing <a:clrScheme>')
        for (const [slot, rawHex] of Object.entries(op.colors)) {
          const hex = normalizeHex(rawHex)
          if (!hex) throw new Error(`Invalid hex color "${rawHex}" for slot "${slot}"`)
          const slotEl = clrScheme.getElementsByTagNameNS(NS_A, slot)[0]
          if (!slotEl) {
            throw new Error(`THEME_SLOT_NOT_FOUND: Color slot "${slot}" not found in ${themePath}`)
          }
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
          if (!latin) throw new Error(`THEME_MALFORMED: Missing <a:majorFont><a:latin> in ${themePath}`)
          latin.setAttribute('typeface', op.major)
        }
        if (op.minor) {
          const latin = fontScheme
            .getElementsByTagNameNS(NS_A, 'minorFont')[0]
            ?.getElementsByTagNameNS(NS_A, 'latin')[0]
          if (!latin) throw new Error(`THEME_MALFORMED: Missing <a:minorFont><a:latin> in ${themePath}`)
          latin.setAttribute('typeface', op.minor)
        }
      }
      zip.file(themePath, serializer.serializeToString(doc))
    }
  }

  // Generate & strictly validate resulting package AND verify every op's postconditions BEFORE committing
  const outBuf = await zip.generateAsync({ type: 'nodebuffer' })
  const verifyZip = await JSZip.loadAsync(outBuf)
  const verifiedDeck = await extractDeckModelFromZip(verifyZip, {
    filePath: targetCanon,
    source: 'file',
    strict: true,
  })
  if (verifiedDeck.slides.length !== orderedSlides.length) {
    throw new Error(
      `PATCH_POSTCONDITION_FAILED: Slide count changed (${orderedSlides.length} -> ${verifiedDeck.slides.length})`,
    )
  }
  for (const op of parsedOps) {
    if (op.op === 'hideSlide' || op.op === 'unhideSlide') {
      const s = verifiedDeck.slides[op.slide - 1]
      const expectedHidden = op.op === 'hideSlide'
      if (!s || s.hidden !== expectedHidden) {
        throw new Error(`PATCH_POSTCONDITION_FAILED: Slide ${op.slide} hidden state did not update`)
      }
    } else if (op.op === 'setThemeColors') {
      const th = verifiedDeck.themes[op.masterIndex]
      if (!th) throw new Error(`PATCH_POSTCONDITION_FAILED: Theme for master ${op.masterIndex} missing`)
      for (const [slot, rawHex] of Object.entries(op.colors)) {
        const expected = normalizeHex(rawHex)
        if (th.colors[slot]?.toUpperCase() !== expected) {
          throw new Error(`PATCH_POSTCONDITION_FAILED: Theme slot "${slot}" did not update to ${expected}`)
        }
      }
    } else if (op.op === 'setThemeFonts') {
      const th = verifiedDeck.themes[op.masterIndex]
      if (!th) throw new Error(`PATCH_POSTCONDITION_FAILED: Theme for master ${op.masterIndex} missing`)
      if (op.major && th.fonts.major !== op.major) {
        throw new Error(`PATCH_POSTCONDITION_FAILED: Major font did not update to "${op.major}"`)
      }
      if (op.minor && th.fonts.minor !== op.minor) {
        throw new Error(`PATCH_POSTCONDITION_FAILED: Minor font did not update to "${op.minor}"`)
      }
    }
  }

  // Re-check file identity (dev, ino, size, mtimeMs) immediately before committing
  if (replacesSource) {
    const afterStat = statSync(sourceCanon)
    if (
      afterStat.dev !== beforeStat.dev ||
      afterStat.ino !== beforeStat.ino ||
      afterStat.mtimeMs !== beforeStat.mtimeMs ||
      afterStat.size !== beforeStat.size
    ) {
      throw new Error(
        `SOURCE_MODIFIED_CONCURRENTLY: "${filePath}" changed on disk while patching. Aborted without overwriting.`,
      )
    }
  } else if (existsSync(targetCanon) && !overwriteExisting) {
    throw new Error(`DESTINATION_EXISTS: Output file "${targetCanon}" appeared concurrently. Aborted.`)
  }

  // Exclusive temp file creation (O_CREAT | O_EXCL) preserving source mode when replacing in-place
  const targetMode = replacesSource ? beforeStat.mode & 0o777 : 0o600
  const tmpPath = join(dirname(targetCanon), `.ppt-patch-${process.pid}-${randomUUID()}.tmp`)
  let createdTmp = false
  try {
    writeTempFileExclusive(tmpPath, outBuf, targetMode)
    createdTmp = true
    if (replacesSource) {
      const finalStat = lstatSync(sourceCanon)
      if (
        finalStat.dev !== beforeStat.dev ||
        finalStat.ino !== beforeStat.ino ||
        finalStat.mtimeMs !== beforeStat.mtimeMs ||
        finalStat.size !== beforeStat.size
      ) {
        throw new Error(
          `SOURCE_MODIFIED_CONCURRENTLY: "${filePath}" changed immediately before rename. Aborted without overwriting.`,
        )
      }
      renameSync(tmpPath, targetCanon)
      createdTmp = false
    } else if (!overwriteExisting) {
      // P0-01: Atomic no-overwrite publish via linkSync (fails atomically with EEXIST on concurrent creation)
      try {
        linkSync(tmpPath, targetCanon)
      } catch (err) {
        if ((err as NodeJS.ErrnoException).code === 'EEXIST') {
          throw new Error(`DESTINATION_EXISTS: Output file "${targetCanon}" already exists (atomic publish aborted).`)
        }
        throw err
      }
      rmSync(tmpPath, { force: true })
      createdTmp = false
    } else {
      renameSync(tmpPath, targetCanon)
      createdTmp = false
    }
  } finally {
    if (createdTmp) {
      rmSync(tmpPath, { force: true })
    }
  }

  return {
    sourcePath: sourceCanon,
    outputPath: targetCanon,
    inPlace: replacesSource,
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

function parseWebpDimensions(buf: Buffer): { width: number; height: number } | undefined {
  if (buf.length < 25) return undefined
  if (buf.subarray(0, 4).toString('ascii') !== 'RIFF' || buf.subarray(8, 12).toString('ascii') !== 'WEBP') {
    return undefined
  }
  const chunkType = buf.subarray(12, 16).toString('ascii')
  if (chunkType === 'VP8X' && buf.length >= 30) {
    const width = 1 + (buf[24]! | (buf[25]! << 8) | (buf[26]! << 16))
    const height = 1 + (buf[27]! | (buf[28]! << 8) | (buf[29]! << 16))
    return width > 0 && height > 0 ? { width, height } : undefined
  }
  if (chunkType === 'VP8 ' && buf.length >= 30 && buf[23] === 0x9d && buf[24] === 0x01 && buf[25] === 0x2a) {
    const width = buf.readUInt16LE(26) & 0x3fff
    const height = buf.readUInt16LE(28) & 0x3fff
    return width > 0 && height > 0 ? { width, height } : undefined
  }
  if (chunkType === 'VP8L' && buf.length >= 25 && buf[20] === 0x2f) {
    const bits = buf.readUInt32LE(21)
    const width = (bits & 0x3fff) + 1
    const height = ((bits >> 14) & 0x3fff) + 1
    return width > 0 && height > 0 ? { width, height } : undefined
  }
  return undefined
}

function parseSvgNumericAttr(raw: string | null): number | undefined {
  if (!raw) return undefined
  const m = raw.trim().match(/^(\d+(?:\.\d+)?)(?:px)?$/)
  if (!m) return undefined
  const n = Number(m[1])
  return Number.isFinite(n) && n > 0 ? n : undefined
}

export function inspectLocalImage(filePath: string): ImageMetadata {
  if (!existsSync(filePath)) {
    throw new Error(`IMAGE_NOT_FOUND: "${filePath}"`)
  }
  const buf = readFileSync(filePath)
  const bytes = buf.byteLength

  // PNG (verify 8-byte signature + IHDR chunk header + positive dimensions)
  if (
    buf.length >= 24 &&
    buf[0] === 0x89 &&
    buf[1] === 0x50 &&
    buf[2] === 0x4e &&
    buf[3] === 0x47 &&
    buf[4] === 0x0d &&
    buf[5] === 0x0a &&
    buf[6] === 0x1a &&
    buf[7] === 0x0a &&
    buf.subarray(12, 16).toString('ascii') === 'IHDR'
  ) {
    const width = buf.readUInt32BE(16)
    const height = buf.readUInt32BE(20)
    if (width > 0 && height > 0) {
      return {
        path: filePath,
        format: 'png',
        bytes,
        width,
        height,
        aspectRatio: Math.round((width / height) * 1000) / 1000,
      }
    }
    return { path: filePath, format: 'unknown', bytes }
  }

  // WebP
  if (
    buf.length >= 16 &&
    buf.subarray(0, 4).toString('ascii') === 'RIFF' &&
    buf.subarray(8, 12).toString('ascii') === 'WEBP'
  ) {
    const dims = parseWebpDimensions(buf)
    return {
      path: filePath,
      format: 'webp',
      bytes,
      ...(dims
        ? { width: dims.width, height: dims.height, aspectRatio: Math.round((dims.width / dims.height) * 1000) / 1000 }
        : {}),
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
        if (width > 0 && height > 0) {
          return {
            path: filePath,
            format: 'jpeg',
            bytes,
            width,
            height,
            aspectRatio: Math.round((width / height) * 1000) / 1000,
          }
        }
        break
      }
      const segLen = buf.readUInt16BE(offset + 2)
      if (segLen < 2) break
      offset += 2 + segLen
    }
    return { path: filePath, format: 'jpeg', bytes }
  }

  // SVG (parse XML root `<svg>` cleanly — reject non-SVG or ambiguous/non-positive dimensions)
  const head = buf
    .subarray(0, Math.min(buf.length, 64 * 1024))
    .toString('utf8')
    .trimStart()
  if (head.startsWith('<svg') || (head.startsWith('<?xml') && head.includes('<svg'))) {
    try {
      const parser = new DOMParser()
      const doc = parser.parseFromString(buf.toString('utf8'), 'text/xml')
      const root = doc.documentElement
      if (root && root.localName === 'svg') {
        let width = parseSvgNumericAttr(root.getAttribute('width'))
        let height = parseSvgNumericAttr(root.getAttribute('height'))
        if (width === undefined || height === undefined) {
          const vb = root
            .getAttribute('viewBox')
            ?.trim()
            .split(/[\s,]+/)
          if (vb && vb.length === 4) {
            const vbW = Number(vb[2])
            const vbH = Number(vb[3])
            if (Number.isFinite(vbW) && vbW > 0 && Number.isFinite(vbH) && vbH > 0) {
              width ??= vbW
              height ??= vbH
            }
          }
        }
        return {
          path: filePath,
          format: 'svg',
          bytes,
          ...(width && height ? { width, height, aspectRatio: Math.round((width / height) * 1000) / 1000 } : {}),
        }
      }
    } catch {
      return { path: filePath, format: 'unknown', bytes }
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
