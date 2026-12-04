import { execFile } from 'node:child_process'
import { createHash } from 'node:crypto'
import {
  chmodSync,
  copyFileSync,
  existsSync,
  mkdirSync,
  readdirSync,
  readFileSync,
  rmSync,
  statSync,
  writeFileSync,
} from 'node:fs'
import { homedir, tmpdir } from 'node:os'
import { basename, join } from 'node:path'
import { promisify } from 'node:util'
import type { DeckModel, SlideModel } from './deck-model.ts'

const execFileAsync = promisify(execFile)

const PNG_MAGIC = Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a])

export interface RenderResultItem {
  slide: number
  path: string
  width: number
  height: number
  cached: boolean
  renderer: 'live' | 'libreoffice'
  cacheKey: string
  annotatedPath?: string
  base64?: string
}

export interface RenderOptions {
  slides?: number[]
  width?: number
  dpi?: number
  outDir?: string
  annotate?: boolean
  inline?: boolean
  clearCache?: boolean
}

export function defaultRenderCacheDir(): string {
  return process.env.POWERPOINT_MCP_RENDER_CACHE_DIR || join(homedir(), '.cache', 'powerpoint-mcp', 'renders')
}

export function ensureSecureDir(dirPath: string): string {
  mkdirSync(dirPath, { recursive: true, mode: 0o700 })
  try {
    chmodSync(dirPath, 0o700)
  } catch {
    // Best effort on non-POSIX filesystems
  }
  return dirPath
}

export function isValidPngBuffer(buf: Buffer): boolean {
  return buf.length >= 24 && buf.subarray(0, 8).equals(PNG_MAGIC)
}

export function readPngDimensions(buf: Buffer): { width: number; height: number } {
  if (!isValidPngBuffer(buf)) {
    throw new Error('Invalid PNG buffer')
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

export function clearRenderCache(dirPath = defaultRenderCacheDir()): { removed: number } {
  if (!existsSync(dirPath)) return { removed: 0 }
  let removed = 0
  for (const name of readdirSync(dirPath)) {
    rmSync(join(dirPath, name), { recursive: true, force: true })
    removed++
  }
  return { removed }
}

export function pruneRenderCache(
  dirPath = defaultRenderCacheDir(),
  maxAgeMs = 24 * 60 * 60 * 1000,
  maxBytes = 200 * 1024 * 1024,
): { removed: number } {
  if (!existsSync(dirPath)) return { removed: 0 }
  const now = Date.now()
  const entries = readdirSync(dirPath)
    .map((name) => {
      const fullPath = join(dirPath, name)
      try {
        const st = statSync(fullPath)
        return { fullPath, mtimeMs: st.mtimeMs, size: st.size, isFile: st.isFile() }
      } catch {
        return null
      }
    })
    .filter((e): e is NonNullable<typeof e> => Boolean(e?.isFile))

  let removed = 0
  const kept: typeof entries = []
  for (const e of entries) {
    if (now - e.mtimeMs > maxAgeMs) {
      rmSync(e.fullPath, { force: true })
      removed++
    } else {
      kept.push(e)
    }
  }

  kept.sort((a, b) => a.mtimeMs - b.mtimeMs)
  let totalBytes = kept.reduce((sum, e) => sum + e.size, 0)
  while (totalBytes > maxBytes && kept.length > 0) {
    const oldest = kept.shift()!
    rmSync(oldest.fullPath, { force: true })
    totalBytes -= oldest.size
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
    .filter((sh) => sh.bounds.width > 0 && sh.bounds.height > 0)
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
  writeFileSync(annotatedPath, svg, { mode: 0o600 })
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
 * Render selected slides of an offline `.pptx` file to PNGs using LibreOffice headless + pdftoppm.
 */
export async function renderOfflinePptx(
  filePath: string,
  deck: DeckModel,
  options: RenderOptions = {},
): Promise<RenderResultItem[]> {
  const outDir = ensureSecureDir(options.outDir ?? defaultRenderCacheDir())
  if (options.clearCache) clearRenderCache(outDir)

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

  const targetSlides =
    options.slides && options.slides.length > 0
      ? deck.slides.filter((s) => options.slides!.includes(s.slide))
      : deck.slides

  const results: RenderResultItem[] = []
  const missingSlides: Array<{ slide: SlideModel; cacheKey: string; pngPath: string }> = []

  for (const slide of targetSlides) {
    const cacheKey = computeRenderCacheKey({
      slideContentHash: slide.contentHash ?? `${deck.revision}-${slide.slide}`,
      rendererId: 'libreoffice',
      rendererVersion: loVersion,
      width,
      dpi,
      annotate,
    })
    const pngPath = join(outDir, `slide-${slide.slide}-${cacheKey}.png`)
    if (existsSync(pngPath)) {
      const buf = readFileSync(pngPath)
      if (isValidPngBuffer(buf)) {
        const dims = readPngDimensions(buf)
        let annotatedPath: string | undefined
        if (annotate) {
          annotatedPath = pngPath.replace(/\.png$/i, '.annotated.svg')
          if (!existsSync(annotatedPath)) {
            annotatedPath = writeAnnotatedSvgOverlay(
              pngPath,
              slide,
              deck.slideWidth,
              deck.slideHeight,
              dims.width,
              dims.height,
            )
          }
        }
        results.push({
          slide: slide.slide,
          path: pngPath,
          width: dims.width,
          height: dims.height,
          cached: true,
          renderer: 'libreoffice',
          cacheKey,
          ...(annotatedPath ? { annotatedPath } : {}),
          ...(inline ? { base64: buf.toString('base64') } : {}),
        })
        continue
      }
    }
    missingSlides.push({ slide, cacheKey, pngPath })
  }

  if (missingSlides.length > 0) {
    const workDir = join(tmpdir(), `ppt-render-${Date.now()}-${Math.random().toString(36).slice(2, 8)}`)
    const profileDir = join(workDir, 'lo-profile')
    mkdirSync(profileDir, { recursive: true, mode: 0o700 })
    try {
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
          filePath,
        ],
        { timeout: 60_000 },
      )

      const pdfName = readdirSync(workDir).find((f) => f.endsWith('.pdf'))
      if (!pdfName) throw new Error('LibreOffice did not produce a PDF output')
      const pdfPath = join(workDir, pdfName)

      const pagePrefix = join(workDir, 'page')
      await execFileAsync('pdftoppm', ['-png', '-r', String(dpi), pdfPath, pagePrefix], { timeout: 60_000 })

      const pageFiles = readdirSync(workDir)
        .filter((f) => /^page-\d+\.png$/.test(f))
        .sort((a, b) => {
          const na = Number.parseInt(a.match(/page-(\d+)\.png/)![1]!, 10)
          const nb = Number.parseInt(b.match(/page-(\d+)\.png/)![1]!, 10)
          return na - nb
        })

      for (const item of missingSlides) {
        const pageFile = pageFiles[item.slide.slide - 1]
        if (!pageFile) {
          throw new Error(`Rendered page for slide ${item.slide.slide} not found (rendered ${pageFiles.length} pages)`)
        }
        copyFileSync(join(workDir, pageFile), item.pngPath)
        try {
          chmodSync(item.pngPath, 0o600)
        } catch {}
        const buf = readFileSync(item.pngPath)
        const dims = readPngDimensions(buf)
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

        results.push({
          slide: item.slide.slide,
          path: item.pngPath,
          width: dims.width,
          height: dims.height,
          cached: false,
          renderer: 'libreoffice',
          cacheKey: item.cacheKey,
          ...(annotatedPath ? { annotatedPath } : {}),
          ...(inline ? { base64: buf.toString('base64') } : {}),
        })
      }
    } finally {
      rmSync(workDir, { recursive: true, force: true })
    }
  }

  pruneRenderCache(outDir)
  return results.sort((a, b) => a.slide - b.slide)
}

/**
 * Render selected slides via a live PowerPoint screenshot callback (`getImageAsBase64`).
 */
export async function renderLiveSlides(
  deck: DeckModel,
  captureBase64: (slideNumber: number, width: number) => Promise<string>,
  options: RenderOptions = {},
): Promise<RenderResultItem[]> {
  const outDir = ensureSecureDir(options.outDir ?? defaultRenderCacheDir())
  if (options.clearCache) clearRenderCache(outDir)

  const width = options.width ?? 960
  const annotate = options.annotate ?? false
  const inline = options.inline ?? false
  const targetSlides =
    options.slides && options.slides.length > 0
      ? deck.slides.filter((s) => options.slides!.includes(s.slide))
      : deck.slides

  const results: RenderResultItem[] = []
  for (const slide of targetSlides) {
    const cacheKey = computeRenderCacheKey({
      slideContentHash: slide.contentHash ?? `${deck.revision}-${slide.slide}`,
      rendererId: 'powerpoint-live',
      rendererVersion: 'officejs-1.8',
      width,
      dpi: 96,
      annotate,
    })
    const pngPath = join(outDir, `live-slide-${slide.slide}-${cacheKey}.png`)
    let cached = false
    let buf: Buffer

    if (existsSync(pngPath)) {
      const existing = readFileSync(pngPath)
      if (isValidPngBuffer(existing)) {
        buf = existing
        cached = true
      } else {
        const b64 = await captureBase64(slide.slide, width)
        buf = Buffer.from(b64, 'base64')
        writeFileSync(pngPath, buf, { mode: 0o600 })
      }
    } else {
      const b64 = await captureBase64(slide.slide, width)
      buf = Buffer.from(b64, 'base64')
      writeFileSync(pngPath, buf, { mode: 0o600 })
    }

    const dims = isValidPngBuffer(buf)
      ? readPngDimensions(buf)
      : { width, height: Math.round((width * deck.slideHeight) / deck.slideWidth) }
    const annotatedPath = annotate
      ? writeAnnotatedSvgOverlay(pngPath, slide, deck.slideWidth, deck.slideHeight, dims.width, dims.height)
      : undefined

    results.push({
      slide: slide.slide,
      path: pngPath,
      width: dims.width,
      height: dims.height,
      cached,
      renderer: 'live',
      cacheKey,
      ...(annotatedPath ? { annotatedPath } : {}),
      ...(inline ? { base64: buf.toString('base64') } : {}),
    })
  }

  pruneRenderCache(outDir)
  return results
}
