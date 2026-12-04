import { execFile } from 'node:child_process'
import { createHash, randomUUID } from 'node:crypto'
import {
  chmodSync,
  closeSync,
  constants,
  copyFileSync,
  existsSync,
  lstatSync,
  mkdirSync,
  openSync,
  readdirSync,
  readFileSync,
  renameSync,
  rmSync,
  statSync,
  utimesSync,
  writeFileSync,
  writeSync,
} from 'node:fs'
import { homedir, tmpdir } from 'node:os'
import { basename, join, resolve } from 'node:path'
import { promisify } from 'node:util'
import { inflateSync } from 'node:zlib'
import { DOMParser, XMLSerializer } from '@xmldom/xmldom'
import JSZip from 'jszip'
import type { DeckModel, SlideModel } from './deck-model.ts'
import { extractDeckModelFromBuffer, parseOoxmlBool } from './offline-extractor.ts'

const execFileAsync = promisify(execFile)

const PNG_MAGIC = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])
const CACHE_MARKER_NAME = '.powerpoint-mcp-render-cache'
const RENDER_ARTIFACT_RE = /^(?:slide|live-slide)-\d+-[a-f0-9]{20}(?:\.png|\.annotated\.svg)$/
const NS_P = 'http://schemas.openxmlformats.org/presentationml/2006/main'

export interface RenderResultItem {
  slide: number
  path: string
  width: number
  height: number
  cached: boolean
  renderer: 'live' | 'libreoffice'
  cacheKey: string
  deckRevision: string
  annotatedPath?: string
  base64?: string
}

export interface RenderOptions {
  slides?: number[]
  width?: number
  dpi?: number
  /** Managed renderer cache directory (must be a private dedicated cache directory). */
  outDir?: string
  /** Optional user export directory; rendered files are copied here and never pruned or cleared. */
  exportDir?: string
  annotate?: boolean
  inline?: boolean
  clearCache?: boolean
  /** For live rendering: callback checked before & after capture to guarantee revision consistency. */
  getCurrentRevision?: () => Promise<string> | string
}

export function defaultRenderCacheDir(): string {
  return process.env.POWERPOINT_MCP_RENDER_CACHE_DIR || join(homedir(), '.cache', 'powerpoint-mcp', 'renders')
}

function validatePrivateDir(dirPath: string): void {
  const st = lstatSync(dirPath)
  if (st.isSymbolicLink() || !st.isDirectory()) {
    throw new Error(`UNSAFE_CACHE_DIR: "${dirPath}" is not a real directory (symlinks are forbidden)`)
  }
  if (typeof process.getuid === 'function' && st.uid !== process.getuid()) {
    throw new Error(`UNSAFE_CACHE_DIR: "${dirPath}" is owned by uid ${st.uid}, expected ${process.getuid()}`)
  }
  if (process.platform !== 'win32' && (st.mode & 0o077) !== 0) {
    throw new Error(
      `UNSAFE_CACHE_DIR: "${dirPath}" permissions ${(st.mode & 0o777).toString(8)} are not owner-only (0700)`,
    )
  }
}

/**
 * Create/verify a private owner-only (0700) cache directory and mark it as renderer-owned.
 * Refuses symlinks, foreign ownership, or pre-existing non-empty directories lacking our marker.
 */
export function ensureSecureDir(dirPath: string): string {
  const abs = resolve(dirPath)
  if (existsSync(abs)) {
    const preStat = lstatSync(abs)
    if (preStat.isSymbolicLink() || !preStat.isDirectory()) {
      throw new Error(`UNSAFE_CACHE_DIR: "${abs}" is not a regular directory`)
    }
    if (typeof process.getuid === 'function' && preStat.uid !== process.getuid()) {
      throw new Error(`UNSAFE_CACHE_DIR: "${abs}" is owned by another user`)
    }
    const markerPath = join(abs, CACHE_MARKER_NAME)
    if (!existsSync(markerPath)) {
      const existing = readdirSync(abs)
      if (existing.length > 0) {
        throw new Error(
          `UNSAFE_CACHE_DIR: Refusing to use non-empty directory "${abs}" as managed render cache (missing ${CACHE_MARKER_NAME} marker). Use exportDir for user export folders.`,
        )
      }
    }
    if (process.platform !== 'win32') {
      chmodSync(abs, 0o700)
    }
    validatePrivateDir(abs)
    if (!existsSync(markerPath)) {
      writeFileSync(markerPath, 'powerpoint-mcp-render-cache-v1\n', { mode: 0o600, flag: 'wx' })
    }
    return abs
  }

  mkdirSync(abs, { recursive: true, mode: 0o700 })
  if (process.platform !== 'win32') {
    chmodSync(abs, 0o700)
  }
  validatePrivateDir(abs)
  writeFileSync(join(abs, CACHE_MARKER_NAME), 'powerpoint-mcp-render-cache-v1\n', { mode: 0o600, flag: 'wx' })
  return abs
}

function assertRendererOwnedCacheDir(dirPath: string): string {
  const abs = resolve(dirPath)
  validatePrivateDir(abs)
  const markerPath = join(abs, CACHE_MARKER_NAME)
  if (!existsSync(markerPath)) {
    throw new Error(
      `UNSAFE_CACHE_DIR: Refusing cache maintenance on "${abs}" because it is not a renderer-owned cache directory (missing ${CACHE_MARKER_NAME}).`,
    )
  }
  const mStat = lstatSync(markerPath)
  if (mStat.isSymbolicLink() || !mStat.isFile()) {
    throw new Error(`UNSAFE_CACHE_DIR: Invalid cache marker at "${markerPath}"`)
  }
  return abs
}

function writeAtomicPrivateFile(destPath: string, data: Buffer | string): void {
  const buf = typeof data === 'string' ? Buffer.from(data, 'utf8') : data
  const tmpPath = `${destPath}.${process.pid}.${randomUUID()}.tmp`
  const fd = openSync(tmpPath, constants.O_CREAT | constants.O_EXCL | constants.O_WRONLY, 0o600)
  let created = true
  try {
    let offset = 0
    while (offset < buf.byteLength) {
      const written = writeSync(fd, buf, offset, buf.byteLength - offset)
      if (written <= 0) throw new Error('Short write while publishing cache artifact')
      offset += written
    }
    closeSync(fd)
    renameSync(tmpPath, destPath)
    created = false
  } catch (err) {
    try {
      closeSync(fd)
    } catch {}
    if (created) rmSync(tmpPath, { force: true })
    throw err
  }
}

function readRegularFileIfSafe(filePath: string): Buffer | null {
  if (!existsSync(filePath)) return null
  const st = lstatSync(filePath)
  if (st.isSymbolicLink() || !st.isFile()) return null
  return readFileSync(filePath)
}

function touchLru(filePath: string): void {
  try {
    const now = new Date()
    utimesSync(filePath, now, now)
  } catch {}
}

const PNG_CRC_TABLE: Uint32Array = (() => {
  const table = new Uint32Array(256)
  for (let n = 0; n < 256; n++) {
    let c = n
    for (let k = 0; k < 8; k++) {
      c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1
    }
    table[n] = c >>> 0
  }
  return table
})()

function crc32(buf: Buffer): number {
  let c = 0xffffffff
  for (let i = 0; i < buf.length; i++) {
    c = PNG_CRC_TABLE[(c ^ buf[i]!) & 0xff]! ^ (c >>> 8)
  }
  return (c ^ 0xffffffff) >>> 0
}

const MAX_PNG_RAW_BYTES = 128 * 1024 * 1024 // 128 MiB decoded pixel ceiling

function computeExpectedPngRawLayout(
  width: number,
  height: number,
  bitDepth: number,
  colorType: number,
  interlace: number,
): { totalBytes: number; scanlineRowStarts: number[] } | null {
  let channels = 0
  if (colorType === 0) {
    if (![1, 2, 4, 8, 16].includes(bitDepth)) return null
    channels = 1
  } else if (colorType === 2) {
    if (![8, 16].includes(bitDepth)) return null
    channels = 3
  } else if (colorType === 3) {
    if (![1, 2, 4, 8].includes(bitDepth)) return null
    channels = 1
  } else if (colorType === 4) {
    if (![8, 16].includes(bitDepth)) return null
    channels = 2
  } else if (colorType === 6) {
    if (![8, 16].includes(bitDepth)) return null
    channels = 4
  } else {
    return null
  }

  const bitsPerPixel = channels * bitDepth
  const rowStarts: number[] = []
  let total = 0

  if (interlace === 0) {
    const rowBytes = 1 + Math.ceil((width * bitsPerPixel) / 8)
    total = height * rowBytes
    if (!Number.isSafeInteger(total) || total > MAX_PNG_RAW_BYTES) return null
    for (let y = 0; y < height; y++) rowStarts.push(y * rowBytes)
    return { totalBytes: total, scanlineRowStarts: rowStarts }
  }

  if (interlace === 1) {
    // Adam7 interlace passes
    const passes: Array<[number, number, number, number]> = [
      [0, 0, 8, 8],
      [4, 0, 8, 8],
      [0, 4, 4, 8],
      [2, 0, 4, 4],
      [0, 2, 2, 4],
      [1, 0, 2, 2],
      [0, 1, 1, 2],
    ]
    for (const [x0, y0, dx, dy] of passes) {
      if (width <= x0 || height <= y0) continue
      const passW = Math.ceil((width - x0) / dx)
      const passH = Math.ceil((height - y0) / dy)
      const rowBytes = 1 + Math.ceil((passW * bitsPerPixel) / 8)
      for (let y = 0; y < passH; y++) {
        rowStarts.push(total)
        total += rowBytes
        if (total > MAX_PNG_RAW_BYTES) return null
      }
    }
    return { totalBytes: total, scanlineRowStarts: rowStarts }
  }

  return null
}

/**
 * Strictly validate a PNG buffer: 8-byte signature, valid IHDR fields & dimensions,
 * CRC-32 verification of every chunk, bounded zlib decompression matching exact
 * scanline layout + valid filter bytes (0..4), and IEND.
 */
export function isValidPngBuffer(buf: Buffer): boolean {
  if (buf.length < 45 || !buf.subarray(0, 8).equals(PNG_MAGIC)) return false
  const ihdrLen = buf.readUInt32BE(8)
  if (ihdrLen !== 13 || buf.subarray(12, 16).toString('ascii') !== 'IHDR') return false
  const width = buf.readUInt32BE(16)
  const height = buf.readUInt32BE(20)
  const bitDepth = buf[24]!
  const colorType = buf[25]!
  const compressionMethod = buf[26]!
  const filterMethod = buf[27]!
  const interlaceMethod = buf[28]!
  if (width === 0 || height === 0 || width > 65_535 || height > 65_535) return false
  if (compressionMethod !== 0 || filterMethod !== 0) return false
  const expectedLayout = computeExpectedPngRawLayout(width, height, bitDepth, colorType, interlaceMethod)
  if (!expectedLayout) return false

  let offset = 8
  let sawIend = false
  const idatChunks: Buffer[] = []

  while (offset + 12 <= buf.length) {
    const chunkLen = buf.readUInt32BE(offset)
    const chunkType = buf.subarray(offset + 4, offset + 8).toString('ascii')
    const dataStart = offset + 8
    const dataEnd = dataStart + chunkLen
    const crcEnd = dataEnd + 4
    if (crcEnd > buf.length) return false

    const expectedCrc = buf.readUInt32BE(dataEnd)
    const actualCrc = crc32(buf.subarray(offset + 4, dataEnd))
    if (actualCrc !== expectedCrc) return false

    if (chunkType === 'IDAT') {
      idatChunks.push(buf.subarray(dataStart, dataEnd))
    } else if (chunkType === 'IEND') {
      sawIend = chunkLen === 0
      break
    }
    offset = crcEnd
  }

  if (!sawIend || idatChunks.length === 0) return false
  try {
    const rawPixels = inflateSync(Buffer.concat(idatChunks), { maxOutputLength: expectedLayout.totalBytes })
    if (rawPixels.byteLength !== expectedLayout.totalBytes) return false
    for (const rowOffset of expectedLayout.scanlineRowStarts) {
      const filterByte = rawPixels[rowOffset]
      if (filterByte === undefined || filterByte > 4) return false
    }
    return true
  } catch {
    return false
  }
}

export function readPngDimensions(buf: Buffer): { width: number; height: number } {
  if (!isValidPngBuffer(buf)) {
    throw new Error('INVALID_PNG: Buffer is not a valid PNG image')
  }
  return {
    width: buf.readUInt32BE(16),
    height: buf.readUInt32BE(20),
  }
}

export function computeRenderCacheKey(params: {
  slideContentHash: string
  rendererId: string
  rendererVersion: string
  width: number
  dpi: number
  annotate: boolean
}): string {
  const h = createHash('sha256')
  h.update(
    JSON.stringify([
      params.slideContentHash,
      params.rendererId,
      params.rendererVersion,
      params.width,
      params.dpi,
      params.annotate,
    ]),
  )
  return h.digest('hex').slice(0, 20)
}

/**
 * Clear ONLY renderer-owned artifacts inside a verified renderer-owned cache directory.
 * Refuses directories lacking the cache marker and never removes unrelated files or subdirectories.
 */
export function clearRenderCache(dirPath = defaultRenderCacheDir()): { removed: number } {
  if (!existsSync(dirPath)) return { removed: 0 }
  const abs = assertRendererOwnedCacheDir(dirPath)
  let removed = 0
  for (const name of readdirSync(abs)) {
    if (!RENDER_ARTIFACT_RE.test(name)) continue
    const full = join(abs, name)
    const st = lstatSync(full)
    if (st.isSymbolicLink() || !st.isFile()) continue
    rmSync(full, { force: true })
    removed++
  }
  return { removed }
}

/**
 * LRU prune ONLY renderer-owned artifacts inside a verified renderer-owned cache directory.
 */
export function pruneRenderCache(
  dirPath = defaultRenderCacheDir(),
  maxAgeMs = 24 * 60 * 60 * 1000,
  maxBytes = 200 * 1024 * 1024,
  protectedPaths?: Set<string>,
): { removed: number } {
  if (!existsSync(dirPath)) return { removed: 0 }
  const abs = assertRendererOwnedCacheDir(dirPath)
  const now = Date.now()
  const entries = readdirSync(abs)
    .filter((name) => RENDER_ARTIFACT_RE.test(name))
    .map((name) => {
      const fullPath = join(abs, name)
      try {
        const st = lstatSync(fullPath)
        if (st.isSymbolicLink() || !st.isFile()) return null
        return { fullPath, lastUsedMs: Math.max(st.atimeMs, st.mtimeMs), size: st.size }
      } catch {
        return null
      }
    })
    .filter((e): e is NonNullable<typeof e> => Boolean(e))

  let removed = 0
  const kept: typeof entries = []
  for (const e of entries) {
    if (protectedPaths?.has(e.fullPath)) {
      kept.push(e)
      continue
    }
    if (now - e.lastUsedMs > maxAgeMs) {
      rmSync(e.fullPath, { force: true })
      removed++
    } else {
      kept.push(e)
    }
  }

  kept.sort((a, b) => a.lastUsedMs - b.lastUsedMs)
  let totalBytes = kept.reduce((sum, e) => sum + e.size, 0)
  for (const candidate of kept) {
    if (totalBytes <= maxBytes) break
    if (protectedPaths?.has(candidate.fullPath)) continue
    rmSync(candidate.fullPath, { force: true })
    totalBytes -= candidate.size
    removed++
  }
  return { removed }
}

function escSvg(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
}

/**
 * Generate a self-contained SVG overlay annotating every shape on the slide with its stable ID and name.
 */
export function writeAnnotatedSvgOverlay(
  pngPath: string,
  slide: SlideModel,
  slideWidthPt: number,
  slideHeightPt: number,
  pngWidth: number,
  pngHeight: number,
): string {
  const annotatedPath = pngPath.replace(/\.png$/i, '.annotated.svg')
  const sx = pngWidth / slideWidthPt
  const sy = pngHeight / slideHeightPt

  const boxes = slide.shapes
    .filter((sh) => sh.boundsResolved !== false && sh.bounds.width > 0 && sh.bounds.height > 0)
    .map((sh) => {
      const x = Math.round(sh.bounds.left * sx)
      const y = Math.round(sh.bounds.top * sy)
      const w = Math.max(1, Math.round(sh.bounds.width * sx))
      const h = Math.max(1, Math.round(sh.bounds.height * sy))
      const label = `#${sh.id} ${sh.name}`.slice(0, 28)
      const labelW = Math.min(w, Math.max(48, label.length * 7 + 10))
      const labelY = Math.max(0, y - 18)
      return [
        `<rect x="${x}" y="${y}" width="${w}" height="${h}" fill="none" stroke="#EF4444" stroke-width="2" stroke-dasharray="6,3"/>`,
        `<rect x="${x}" y="${labelY}" width="${labelW}" height="18" rx="3" fill="#EF4444" fill-opacity="0.9"/>`,
        `<text x="${x + 5}" y="${labelY + 13}" font-family="monospace" font-size="11" fill="#FFFFFF">${escSvg(label)}</text>`,
      ].join('')
    })
    .join('\n  ')

  const svg = `<?xml version="1.0" encoding="UTF-8"?>
<svg xmlns="http://www.w3.org/2000/svg" width="${pngWidth}" height="${pngHeight}" viewBox="0 0 ${pngWidth} ${pngHeight}">
  <image href="${escSvg(basename(pngPath))}" x="0" y="0" width="${pngWidth}" height="${pngHeight}"/>
  ${boxes}
</svg>
`
  writeAtomicPrivateFile(annotatedPath, svg)
  return annotatedPath
}

let cachedLibreOfficeVersion: string | null = null

export async function detectLibreOfficeVersion(): Promise<string | null> {
  if (cachedLibreOfficeVersion !== null) return cachedLibreOfficeVersion
  try {
    const { stdout } = await execFileAsync('soffice', ['--version'], { timeout: 5_000 })
    cachedLibreOfficeVersion = stdout.trim() || 'libreoffice-unknown'
    return cachedLibreOfficeVersion
  } catch {
    return null
  }
}

/**
 * Prepare a private copy of an immutable PPTX buffer with any `show="0"` hidden-slide flags
 * cleared so LibreOffice PDF export emits 1 page per presentation slide in exact 1-to-1 order.
 */
async function buildAllVisibleSnapshotBuffer(snapshotBuf: Buffer, hasHiddenSlides: boolean): Promise<Buffer> {
  if (!hasHiddenSlides) return snapshotBuf
  const zip = await JSZip.loadAsync(snapshotBuf)
  const parser = new DOMParser()
  const serializer = new XMLSerializer()
  for (const path of Object.keys(zip.files)) {
    if (!/^ppt\/slides\/slide\d+\.xml$/.test(path)) continue
    const xml = await zip.file(path)!.async('string')
    const doc = parser.parseFromString(xml, 'text/xml')
    const sld = doc.getElementsByTagNameNS(NS_P, 'sld')[0]
    if (sld && parseOoxmlBool(sld.getAttribute('show')) === false) {
      sld.removeAttribute('show')
      zip.file(path, serializer.serializeToString(doc))
    }
  }
  return zip.generateAsync({ type: 'nodebuffer' })
}

function maybeExportCopy(srcPath: string, exportDir?: string): string {
  if (!exportDir) return srcPath
  mkdirSync(exportDir, { recursive: true })
  const dest = join(resolve(exportDir), basename(srcPath))
  copyFileSync(srcPath, dest)
  return dest
}

/**
 * Render selected slides of an offline `.pptx` file to PNGs using LibreOffice headless + pdftoppm.
 * Reads an immutable snapshot once so extracted DeckModel, cache keys, and rendered pixels always
 * belong to the exact same revision (even if the source file changes concurrently).
 */
export async function renderOfflinePptx(
  filePath: string,
  expectedDeck?: DeckModel,
  options: RenderOptions = {},
): Promise<RenderResultItem[]> {
  const cacheDir = ensureSecureDir(options.outDir ?? defaultRenderCacheDir())
  if (options.clearCache) clearRenderCache(cacheDir)

  // P1-13 & P1-18: Bound compressed file size BEFORE reading immutable snapshot once
  const srcStat = statSync(filePath)
  if (srcStat.size > 100 * 1024 * 1024) {
    throw new Error(`PPTX_TOO_LARGE: "${filePath}" exceeds 100 MiB size limit`)
  }
  const snapshotBuf = readFileSync(filePath)
  const deck = await extractDeckModelFromBuffer(snapshotBuf, { filePath, source: 'file', strict: true })
  if (expectedDeck && expectedDeck.revision !== deck.revision) {
    throw new Error(
      `REVISION_CHANGED_DURING_RENDER: File "${filePath}" changed on disk (expected revision ${expectedDeck.revision}, found ${deck.revision}). Re-read before rendering.`,
    )
  }

  const dpi = options.dpi ?? 150
  const width = options.width ?? 1280
  const annotate = options.annotate ?? false
  const inline = options.inline ?? false
  const loVersion = await detectLibreOfficeVersion()
  if (!loVersion) {
    throw new Error(
      'RENDERER_UNAVAILABLE: LibreOffice (`soffice`) not found in PATH. Install LibreOffice for offline .pptx rendering, or target a live PowerPoint presentation.',
    )
  }

  let targetSlides: SlideModel[]
  if (options.slides !== undefined) {
    if (options.slides.length === 0) {
      throw new Error('INVALID_SLIDE_SELECTION: slides array must not be empty')
    }
    const existing = new Set(deck.slides.map((s) => s.slide))
    const missing = options.slides.filter((n) => !existing.has(n))
    if (missing.length > 0) {
      throw new Error(`INVALID_SLIDE_SELECTION: slide(s) [${missing.join(', ')}] do not exist`)
    }
    targetSlides = deck.slides.filter((s) => options.slides!.includes(s.slide))
  } else {
    targetSlides = deck.slides
  }

  const results: RenderResultItem[] = []
  const missingSlides: Array<{ slide: SlideModel; cacheKey: string; pngPath: string }> = []
  const protectedPaths = new Set<string>()

  for (const slide of targetSlides) {
    const cacheKey = computeRenderCacheKey({
      slideContentHash: slide.contentHash ?? `${deck.revision}-${slide.slide}`,
      rendererId: 'libreoffice',
      rendererVersion: loVersion,
      width,
      dpi,
      annotate,
    })
    const pngPath = join(cacheDir, `slide-${slide.slide}-${cacheKey}.png`)
    const existingBuf = readRegularFileIfSafe(pngPath)
    if (existingBuf && isValidPngBuffer(existingBuf)) {
      touchLru(pngPath)
      protectedPaths.add(pngPath)
      const dims = readPngDimensions(existingBuf)
      let annotatedPath: string | undefined
      if (annotate) {
        const candidateSvg = pngPath.replace(/\.png$/i, '.annotated.svg')
        if (readRegularFileIfSafe(candidateSvg)) {
          touchLru(candidateSvg)
          annotatedPath = candidateSvg
        } else {
          annotatedPath = writeAnnotatedSvgOverlay(
            pngPath,
            slide,
            deck.slideWidth,
            deck.slideHeight,
            dims.width,
            dims.height,
          )
        }
        protectedPaths.add(annotatedPath)
      }
      const exportedPng = maybeExportCopy(pngPath, options.exportDir)
      const exportedSvg = annotatedPath ? maybeExportCopy(annotatedPath, options.exportDir) : undefined
      results.push({
        slide: slide.slide,
        path: exportedPng,
        width: dims.width,
        height: dims.height,
        cached: true,
        renderer: 'libreoffice',
        cacheKey,
        deckRevision: deck.revision,
        ...(exportedSvg ? { annotatedPath: exportedSvg } : {}),
        ...(inline ? { base64: existingBuf.toString('base64') } : {}),
      })
      continue
    }
    missingSlides.push({ slide, cacheKey, pngPath })
  }

  if (missingSlides.length > 0) {
    const workDir = join(tmpdir(), `ppt-render-${process.pid}-${randomUUID()}`)
    const profileDir = join(workDir, 'lo-profile')
    mkdirSync(profileDir, { recursive: true, mode: 0o700 })
    try {
      // P1-16 & P1-18: Render from immutable snapshot with all slides unhidden so page N === slide N
      const hasHiddenSlides = deck.slides.some((s) => s.hidden)
      const renderBuf = await buildAllVisibleSnapshotBuffer(snapshotBuf, hasHiddenSlides)
      const snapshotPath = join(workDir, 'deck.pptx')
      writeAtomicPrivateFile(snapshotPath, renderBuf)

      await execFileAsync(
        'soffice',
        [
          '--headless',
          '--nologo',
          '--nofirststartwizard',
          `-env:UserInstallation=file://${profileDir}`,
          '--convert-to',
          'pdf',
          '--outdir',
          workDir,
          snapshotPath,
        ],
        { timeout: 60_000 },
      )

      const pdfName = readdirSync(workDir).find((f) => f.endsWith('.pdf'))
      if (!pdfName) throw new Error('LibreOffice did not produce a PDF output')
      const pdfPath = join(workDir, pdfName)

      const pagePrefix = join(workDir, 'page')
      // P2-07: Honor `width` explicitly via pdftoppm `-scale-to-x <width> -scale-to-y -1`
      const pdftoppmArgs =
        options.width !== undefined
          ? ['-png', '-scale-to-x', String(width), '-scale-to-y', '-1', pdfPath, pagePrefix]
          : ['-png', '-r', String(dpi), pdfPath, pagePrefix]
      await execFileAsync('pdftoppm', pdftoppmArgs, { timeout: 60_000 })

      const pageFiles = readdirSync(workDir)
        .filter((f) => /^page-\d+\.png$/.test(f))
        .sort((a, b) => {
          const na = Number.parseInt(a.match(/page-(\d+)\.png/)![1]!, 10)
          const nb = Number.parseInt(b.match(/page-(\d+)\.png/)![1]!, 10)
          return na - nb
        })

      if (pageFiles.length !== deck.slides.length) {
        throw new Error(
          `RENDER_PAGE_COUNT_MISMATCH: LibreOffice emitted ${pageFiles.length} PDF page(s) for a ${deck.slides.length}-slide deck`,
        )
      }

      for (const item of missingSlides) {
        const pageFile = pageFiles[item.slide.slide - 1]
        if (!pageFile) {
          throw new Error(`Rendered page for slide ${item.slide.slide} not found (rendered ${pageFiles.length} pages)`)
        }
        const buf = readFileSync(join(workDir, pageFile))
        const dims = readPngDimensions(buf)
        writeAtomicPrivateFile(item.pngPath, buf)
        protectedPaths.add(item.pngPath)
        const annotatedPath = annotate
          ? writeAnnotatedSvgOverlay(
              item.pngPath,
              item.slide,
              deck.slideWidth,
              deck.slideHeight,
              dims.width,
              dims.height,
            )
          : undefined
        if (annotatedPath) protectedPaths.add(annotatedPath)

        const exportedPng = maybeExportCopy(item.pngPath, options.exportDir)
        const exportedSvg = annotatedPath ? maybeExportCopy(annotatedPath, options.exportDir) : undefined

        results.push({
          slide: item.slide.slide,
          path: exportedPng,
          width: dims.width,
          height: dims.height,
          cached: false,
          renderer: 'libreoffice',
          cacheKey: item.cacheKey,
          deckRevision: deck.revision,
          ...(exportedSvg ? { annotatedPath: exportedSvg } : {}),
          ...(inline ? { base64: buf.toString('base64') } : {}),
        })
      }
    } finally {
      rmSync(workDir, { recursive: true, force: true })
    }
  }

  pruneRenderCache(cacheDir, 24 * 60 * 60 * 1000, 200 * 1024 * 1024, protectedPaths)
  return results.sort((a, b) => a.slide - b.slide)
}

/**
 * Render selected slides via a live PowerPoint screenshot callback (`getImageAsBase64`).
 * Validates PNG integrity before writing to cache and checks revision consistency around capture.
 */
export async function renderLiveSlides(
  deck: DeckModel,
  captureBase64: (slideNumber: number, width: number) => Promise<string>,
  options: RenderOptions & { getCurrentRevision: () => Promise<string> | string },
): Promise<RenderResultItem[]> {
  const cacheDir = ensureSecureDir(options.outDir ?? defaultRenderCacheDir())
  if (options.clearCache) clearRenderCache(cacheDir)

  const width = options.width ?? 960
  const annotate = options.annotate ?? false
  const inline = options.inline ?? false

  let targetSlides: SlideModel[]
  if (options.slides !== undefined) {
    if (options.slides.length === 0) {
      throw new Error('INVALID_SLIDE_SELECTION: slides array must not be empty')
    }
    const existing = new Set(deck.slides.map((s) => s.slide))
    const missing = options.slides.filter((n) => !existing.has(n))
    if (missing.length > 0) {
      throw new Error(`INVALID_SLIDE_SELECTION: slide(s) [${missing.join(', ')}] do not exist`)
    }
    targetSlides = deck.slides.filter((s) => options.slides!.includes(s.slide))
  } else {
    targetSlides = deck.slides
  }

  const protectedPaths = new Set<string>()
  const results: RenderResultItem[] = []

  if (typeof options.getCurrentRevision !== 'function') {
    throw new Error('MISSING_REVISION_CALLBACK: renderLiveSlides requires getCurrentRevision')
  }

  for (const slide of targetSlides) {
    const revBefore = await options.getCurrentRevision()
    if (revBefore !== deck.revision) {
      throw new Error(
        `REVISION_CHANGED_DURING_RENDER: Live deck revision changed before render (${deck.revision} -> ${revBefore})`,
      )
    }

    const cacheKey = computeRenderCacheKey({
      slideContentHash: slide.contentHash ?? `${deck.revision}-${slide.slide}`,
      rendererId: 'powerpoint-live',
      rendererVersion: 'officejs-1.8',
      width,
      dpi: 96,
      annotate,
    })
    const pngPath = join(cacheDir, `live-slide-${slide.slide}-${cacheKey}.png`)
    let cached = false
    let buf: Buffer

    const existing = readRegularFileIfSafe(pngPath)
    if (existing && isValidPngBuffer(existing)) {
      touchLru(pngPath)
      buf = existing
      cached = true
    } else {
      const b64 = await captureBase64(slide.slide, width)
      const revAfter = await options.getCurrentRevision()
      if (revAfter !== deck.revision) {
        throw new Error(
          `REVISION_CHANGED_DURING_RENDER: Live deck revision changed during capture (${deck.revision} -> ${revAfter})`,
        )
      }
      buf = Buffer.from(b64, 'base64')
      // P1-20: Validate PNG strictly BEFORE publishing to cache; never fabricate dimensions
      if (!isValidPngBuffer(buf)) {
        throw new Error(`INVALID_PNG_CAPTURE: Live screenshot for slide ${slide.slide} is not a valid PNG image`)
      }
      writeAtomicPrivateFile(pngPath, buf)
    }

    protectedPaths.add(pngPath)
    const dims = readPngDimensions(buf)
    const annotatedPath = annotate
      ? writeAnnotatedSvgOverlay(pngPath, slide, deck.slideWidth, deck.slideHeight, dims.width, dims.height)
      : undefined
    if (annotatedPath) protectedPaths.add(annotatedPath)

    const exportedPng = maybeExportCopy(pngPath, options.exportDir)
    const exportedSvg = annotatedPath ? maybeExportCopy(annotatedPath, options.exportDir) : undefined

    results.push({
      slide: slide.slide,
      path: exportedPng,
      width: dims.width,
      height: dims.height,
      cached,
      renderer: 'live',
      cacheKey,
      deckRevision: deck.revision,
      ...(exportedSvg ? { annotatedPath: exportedSvg } : {}),
      ...(inline ? { base64: buf.toString('base64') } : {}),
    })
  }

  pruneRenderCache(cacheDir, 24 * 60 * 60 * 1000, 200 * 1024 * 1024, protectedPaths)
  return results
}
