import { DOMParser, type Document, type Element, XMLSerializer } from '@xmldom/xmldom'
import JSZip from 'jszip'
import type { WebSocket } from 'ws'
import type { ConnectionPool } from './bridge.ts'

const SLIDE_XML_PATH = 'ppt/slides/slide1.xml'

// ---------------------------------------------------------------------------
// Export slide as base64 zip via add-in
// ---------------------------------------------------------------------------

export interface ExportedSlide {
  base64: string
  slideId: string
  prevSlideId: string | null
}

export async function exportSlide(
  pool: ConnectionPool,
  slideIndex: number,
  targetWs: WebSocket,
  timeout?: number,
): Promise<ExportedSlide> {
  const code = `
    var slides = context.presentation.slides;
    slides.load("items");
    await context.sync();
    if (${slideIndex} >= slides.items.length) {
      throw new Error("Slide index " + ${slideIndex} + " out of range (presentation has " + slides.items.length + " slides)");
    }
    var slide = slides.items[${slideIndex}];
    var result = slide.exportAsBase64();
    await context.sync();
    var prevSlideId = ${slideIndex} > 0 ? slides.items[${slideIndex} - 1].id : null;
    return { base64: result.value, slideId: slide.id, prevSlideId: prevSlideId };
  `
  return (await pool.sendCommand('executeCode', { code }, targetWs, timeout)) as ExportedSlide
}

// ---------------------------------------------------------------------------
// Reimport modified slide (delete old + insert modified at same position)
// ---------------------------------------------------------------------------

export async function reimportSlide(
  pool: ConnectionPool,
  modifiedBase64: string,
  slideId: string,
  prevSlideId: string | null,
  targetWs: WebSocket,
  timeout?: number,
): Promise<void> {
  const optionsParts = ['formatting: "KeepSourceFormatting"']
  if (prevSlideId) {
    optionsParts.push(`targetSlideId: "${prevSlideId}"`)
  }
  const optionsStr = `{ ${optionsParts.join(', ')} }`

  // The base64 is embedded directly in the code string — it stays server-side
  // and never enters Claude's context.
  const code = `
    var slides = context.presentation.slides;
    slides.load("items");
    await context.sync();
    var countBefore = slides.items.length;
    // Find and delete the original slide by ID
    var found = false;
    for (var i = 0; i < slides.items.length; i++) {
      if (slides.items[i].id === "${slideId}") {
        slides.items[i].delete();
        found = true;
        break;
      }
    }
    if (!found) {
      throw new Error("Original slide not found for reimport (ID: ${slideId})");
    }
    // Batch delete + insert in one sync to reduce the window for partial failure
    context.presentation.insertSlidesFromBase64("${modifiedBase64}", ${optionsStr});
    await context.sync();
    // Verify slide count is unchanged (deleted one, inserted one)
    slides.load("items");
    await context.sync();
    if (slides.items.length !== countBefore) {
      throw new Error("Reimport verification failed: expected " + countBefore + " slides but found " + slides.items.length);
    }
    return { success: true };
  `
  await pool.sendCommand('executeCode', { code }, targetWs, timeout)
}

// ---------------------------------------------------------------------------
// XML helpers
// ---------------------------------------------------------------------------

export const NS_P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
export const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'

export function escapeXml(text: string): string {
  return text
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;')
}

export function parseSlideXml(xmlString: string): Document {
  return new DOMParser().parseFromString(xmlString, 'text/xml')
}

export function serializeXml(doc: Document | Element): string {
  return new XMLSerializer().serializeToString(doc)
}

/**
 * Find a <p:sp> shape element by matching <p:cNvPr id="shapeId">.
 * Shape IDs from Office.js are strings like "5" — the OOXML id attribute matches.
 */
export function findShapeById(doc: Document, shapeId: string): Element | null {
  const shapes = doc.getElementsByTagNameNS(NS_P, 'sp')
  for (let i = 0; i < shapes.length; i++) {
    const shape = shapes[i]!
    const nvSpPr = shape.getElementsByTagNameNS(NS_P, 'nvSpPr')
    if (nvSpPr.length === 0) continue
    const cNvPr = nvSpPr[0]!.getElementsByTagNameNS(NS_P, 'cNvPr')
    if (cNvPr.length > 0 && cNvPr[0]!.getAttribute('id') === shapeId) {
      return shape
    }
  }
  return null
}

/**
 * Extract all <a:p> elements from a shape's <p:txBody> as serialized XML string.
 */
export function extractParagraphs(shape: Element): string {
  const txBody = shape.getElementsByTagNameNS(NS_P, 'txBody')
  if (txBody.length === 0) {
    throw new Error('Shape has no text body (<p:txBody>)')
  }
  const body = txBody[0]!
  const paragraphs = body.getElementsByTagNameNS(NS_A, 'p')
  const parts: string[] = []
  for (let i = 0; i < paragraphs.length; i++) {
    parts.push(serializeXml(paragraphs[i]!))
  }
  return parts.join('')
}

/**
 * Replace all <a:p> elements in a shape's <p:txBody>, preserving <a:bodyPr> and <a:lstStyle>.
 */
export function replaceParagraphs(doc: Document, shape: Element, paragraphXml: string): void {
  const txBody = shape.getElementsByTagNameNS(NS_P, 'txBody')
  if (txBody.length === 0) {
    throw new Error('Shape has no text body (<p:txBody>)')
  }
  const body = txBody[0]!

  // Save <a:bodyPr> and <a:lstStyle>
  const bodyPr = body.getElementsByTagNameNS(NS_A, 'bodyPr')[0] ?? null
  const lstStyle = body.getElementsByTagNameNS(NS_A, 'lstStyle')[0] ?? null

  // Remove all children
  while (body.firstChild) {
    body.removeChild(body.firstChild)
  }

  // Re-append preserved elements
  if (bodyPr) body.appendChild(bodyPr)
  if (lstStyle) body.appendChild(lstStyle)

  // Parse and import new paragraphs
  const wrapper = `<wrapper xmlns:a="${NS_A}">${paragraphXml}</wrapper>`
  const fragDoc = new DOMParser().parseFromString(wrapper, 'text/xml')
  if (!fragDoc.documentElement) throw new Error('Failed to parse paragraph XML')
  const newParagraphs = fragDoc.documentElement.childNodes
  for (let i = 0; i < newParagraphs.length; i++) {
    const imported = doc.importNode(newParagraphs[i]!, true)
    body.appendChild(imported)
  }
}

/**
 * Replace a shape's <p:sp> element in the document with new XML.
 */
export function replaceShape(doc: Document, oldShape: Element, newShapeXml: string): void {
  const fragDoc = new DOMParser().parseFromString(newShapeXml, 'text/xml')
  if (!fragDoc.documentElement) throw new Error('Failed to parse shape XML')
  const imported = doc.importNode(fragDoc.documentElement, true)
  oldShape.parentNode!.replaceChild(imported, oldShape)
}

// ---------------------------------------------------------------------------
// Zip helpers
// ---------------------------------------------------------------------------

/** List all file paths in a zip (excludes directory entries). */
export function listZipPaths(zip: JSZip): string[] {
  const paths: string[] = []
  zip.forEach((relativePath, file) => {
    if (!file.dir) paths.push(relativePath)
  })
  return paths.sort()
}

/** Extract specific files from a base64 zip. If paths omitted, extracts all text/xml files. */
export async function extractZipFiles(
  base64: string,
  paths?: string[],
): Promise<{ zip: JSZip; files: Record<string, string> }> {
  const zip = await JSZip.loadAsync(base64, { base64: true })
  const files: Record<string, string> = {}

  if (paths) {
    for (const path of paths) {
      const file = zip.file(path)
      if (!file) {
        throw new Error(`File not found in zip: ${path}`)
      }
      files[path] = await file.async('string')
    }
  } else {
    // Auto-discover: extract all text/xml files (skip binary media)
    const allPaths = listZipPaths(zip)
    for (const path of allPaths) {
      if (path.endsWith('/')) continue // skip directories
      if (path.match(/\.(xml|rels)$/) || path === '[Content_Types].xml') {
        const file = zip.file(path)
        if (file) {
          files[path] = await file.async('string')
        }
      }
    }
  }

  return { zip, files }
}

/** Update multiple files in a zip and regenerate as base64. Can add new files. */
export async function updateZipFiles(zip: JSZip, files: Record<string, string>): Promise<string> {
  for (const [path, content] of Object.entries(files)) {
    zip.file(path, content)
  }
  return await zip.generateAsync({ type: 'base64' })
}

const CONTENT_TYPE_MAP: Record<string, string> = {
  'ppt/charts/': 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml',
  'ppt/notesSlides/': 'application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml',
}

/**
 * Auto-register Content_Types for newly added files.
 * Reads [Content_Types].xml, adds <Override> entries for known file types,
 * and writes back. Only adds entries not already present.
 */
export async function autoRegisterContentTypes(zip: JSZip, newPaths: string[]): Promise<void> {
  const overrides: Array<{ partName: string; contentType: string }> = []
  for (const path of newPaths) {
    for (const [prefix, contentType] of Object.entries(CONTENT_TYPE_MAP)) {
      if (path.startsWith(prefix) && path.endsWith('.xml')) {
        overrides.push({ partName: `/${path}`, contentType })
      }
    }
  }
  if (overrides.length === 0) return

  const ctFile = zip.file('[Content_Types].xml')
  if (!ctFile) return

  let ctXml = await ctFile.async('string')
  for (const { partName, contentType } of overrides) {
    if (ctXml.includes(`PartName="${partName}"`)) continue
    // Insert before closing </Types>
    const override = `<Override PartName="${partName}" ContentType="${contentType}"/>`
    ctXml = ctXml.replace('</Types>', `${override}</Types>`)
  }
  zip.file('[Content_Types].xml', ctXml)
}

// ---------------------------------------------------------------------------
// Shared zip-edit → reimport flow (edit_slide_zip, edit_slide_chart, edit_speaker_notes)
// ---------------------------------------------------------------------------

/**
 * Apply a set of file edits to an exported slide zip and return the resulting
 * base64 plus the list of newly added parts. Pure (no network): suitable for
 * unit testing. New parts get their Content_Types auto-registered unless the
 * caller already supplied a `[Content_Types].xml` override in `files`.
 */
export async function buildEditedZipBase64(
  exportedBase64: string,
  files: Record<string, string>,
): Promise<{ base64: string; newPaths: string[] }> {
  const { zip } = await extractZipFiles(exportedBase64)

  const existingPaths = new Set(listZipPaths(zip))
  const newPaths = Object.keys(files).filter((p) => !existingPaths.has(p))

  const modifiedBase64 = await updateZipFiles(zip, files)

  if (newPaths.length > 0 && !files['[Content_Types].xml']) {
    const { zip: updatedZip } = await extractZipFiles(modifiedBase64)
    await autoRegisterContentTypes(updatedZip, newPaths)
    const finalBase64 = await updatedZip.generateAsync({ type: 'base64' })
    return { base64: finalBase64, newPaths }
  }

  return { base64: modifiedBase64, newPaths }
}

/**
 * Build the edited zip via {@link buildEditedZipBase64} and reimport the slide
 * into the live presentation. Returns the newly added parts (for result text).
 */
export async function applyZipEditAndReimport(
  pool: ConnectionPool,
  exported: ExportedSlide,
  files: Record<string, string>,
  targetWs: WebSocket,
): Promise<string[]> {
  const { base64, newPaths } = await buildEditedZipBase64(exported.base64, files)
  await reimportSlide(pool, base64, exported.slideId, exported.prevSlideId, targetWs)
  return newPaths
}

// Legacy wrappers — used by existing read/edit_shape_paragraphs and read/edit_slide_xml tools
export async function extractSlideXmlFromZip(base64: string): Promise<{ zip: JSZip; xmlString: string }> {
  const { zip, files } = await extractZipFiles(base64, [SLIDE_XML_PATH])
  return { zip, xmlString: files[SLIDE_XML_PATH]! }
}

export async function updateSlideXmlInZip(zip: JSZip, xmlString: string): Promise<string> {
  return await updateZipFiles(zip, { [SLIDE_XML_PATH]: xmlString })
}

// ---------------------------------------------------------------------------
// Theme extraction from exported slide zip
// ---------------------------------------------------------------------------

export interface ThemeInfo {
  name: string
  colors: Record<string, string>
  fonts: { major: string; minor: string }
}

export async function extractThemeFromZip(base64: string): Promise<ThemeInfo> {
  const zip = await JSZip.loadAsync(base64, { base64: true })
  // Find the theme file (usually ppt/theme/theme1.xml)
  const themePath = Object.keys(zip.files).find((p) => p.startsWith('ppt/theme/') && p.endsWith('.xml'))
  if (!themePath) throw new Error('No theme file found in zip')
  const themeXml = await zip.file(themePath)!.async('string')
  const doc = new DOMParser().parseFromString(themeXml, 'text/xml')

  // Extract color scheme
  const clrScheme = doc.getElementsByTagNameNS(NS_A, 'clrScheme')[0]
  const colors: Record<string, string> = {}
  if (clrScheme) {
    for (let i = 0; i < clrScheme.childNodes.length; i++) {
      const node = clrScheme.childNodes[i] as Element
      if (node.nodeType !== 1) continue // skip text nodes
      const tag = node.localName
      if (!tag) continue
      // Color value is in the first child element's val attribute (srgbClr or sysClr)
      const valElem = node.getElementsByTagNameNS(NS_A, 'srgbClr')[0] ?? node.getElementsByTagNameNS(NS_A, 'sysClr')[0]
      if (valElem) {
        colors[tag] = valElem.getAttribute('val') ?? valElem.getAttribute('lastClr') ?? ''
      }
    }
  }

  // Extract font scheme
  const fontScheme = doc.getElementsByTagNameNS(NS_A, 'fontScheme')[0]
  const majorLatin = fontScheme?.getElementsByTagNameNS(NS_A, 'majorFont')[0]?.getElementsByTagNameNS(NS_A, 'latin')[0]
  const minorLatin = fontScheme?.getElementsByTagNameNS(NS_A, 'minorFont')[0]?.getElementsByTagNameNS(NS_A, 'latin')[0]

  return {
    name: clrScheme?.getAttribute('name') ?? 'Unknown',
    colors,
    fonts: {
      major: majorLatin?.getAttribute('typeface') ?? '',
      minor: minorLatin?.getAttribute('typeface') ?? '',
    },
  }
}

// ---------------------------------------------------------------------------
// Layout extraction from full presentation zip
// ---------------------------------------------------------------------------

const NS_RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const LAYOUT_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout'

// TODO: consider reading <p:tag> elements for agent-specific metadata (agent:* prefix)

const EMU_PER_PT = 12700
function emuToPoints(emu: number): number {
  return Math.round((emu / EMU_PER_PT) * 100) / 100
}

export interface PlaceholderInfo {
  type: string // <p:ph type="...">, default "obj" per OOXML spec
  idx?: number // <p:ph idx="...">
  name?: string // <p:cNvPr name="..."> — shape name, visible in Selection Pane
  description?: string // <p:cNvPr descr="..."> — alt text, visible as tooltip
  sz?: string // <p:ph sz="..."> — "full"/"half"/"quarter"
  left?: number // points, from <a:xfrm>; undefined = inherited from master
  top?: number
  width?: number
  height?: number
}

export interface LayoutInfo {
  index: number
  /** Zero-based master ordinal (presentation order when available). Distinguishes layouts that share a name across masters — see #120. */
  masterIndex: number
  /** Zero-based position of this layout within its own master's layout list. Together with masterIndex, matches Office.js's masters.items[m].layouts.items[i] enumeration. */
  layoutIndexInMaster: number
  name: string
  type?: string // <p:sldLayout type="...">, e.g. "blank", "twoObj", "secHead"
  placeholders: PlaceholderInfo[]
  usedBySlides?: number[]
}

/** One slide master's layout-rels file, in presentation order when resolvable. */
interface OrderedMasterRels {
  masterIndex: number
  masterRelsPath: string
}

function filenameSortedMasterRelsFiles(zip: JSZip): string[] {
  return Object.keys(zip.files)
    .filter((f) => /^ppt\/slideMasters\/_rels\/slideMaster\d+\.xml\.rels$/.test(f))
    .sort((a, b) => {
      const na = Number.parseInt(a.match(/slideMaster(\d+)/)![1]!, 10)
      const nb = Number.parseInt(b.match(/slideMaster(\d+)/)![1]!, 10)
      return na - nb
    })
}

/**
 * Resolve every slide master's rels file, ordered by <p:sldMasterIdLst> +
 * presentation.xml.rels when both are present (matches Office.js's own
 * masters.items enumeration order). Falls back to ascending numeric
 * slideMasterN.xml.rels filename order — the only signal available to unit
 * tests and to files without a presentation.xml part.
 */
async function resolveOrderedMasterRelsPaths(zip: JSZip, parser: DOMParser): Promise<OrderedMasterRels[]> {
  const presFile = zip.file('ppt/presentation.xml')
  const presRelsFile = zip.file('ppt/_rels/presentation.xml.rels')
  if (presFile && presRelsFile) {
    const presDoc = parser.parseFromString(await presFile.async('string'), 'text/xml')
    const presRelsDoc = parser.parseFromString(await presRelsFile.async('string'), 'text/xml')

    const rIdToTarget = new Map<string, string>()
    const presRels = presRelsDoc.getElementsByTagNameNS(NS_RELS, 'Relationship')
    for (let i = 0; i < presRels.length; i++) {
      const id = presRels[i]!.getAttribute('Id')
      const target = presRels[i]!.getAttribute('Target')
      if (id && target) rIdToTarget.set(id, target.startsWith('ppt/') ? target : `ppt/${target}`)
    }

    const ordered: OrderedMasterRels[] = []
    const sldMasterIds = presDoc.getElementsByTagNameNS(NS_P, 'sldMasterId')
    for (let idx = 0; idx < sldMasterIds.length; idx++) {
      const rId = sldMasterIds[idx]!.getAttributeNS(NS_R, 'id')
      const masterPath = rId ? rIdToTarget.get(rId) : undefined
      if (!masterPath) continue
      const fileName = masterPath.split('/').pop()!
      const relsPath = masterPath.replace(fileName, `_rels/${fileName}.rels`)
      if (zip.file(relsPath)) ordered.push({ masterIndex: idx, masterRelsPath: relsPath })
    }
    if (ordered.length > 0) return ordered
  }

  return filenameSortedMasterRelsFiles(zip).map((masterRelsPath, masterIndex) => ({ masterIndex, masterRelsPath }))
}

export async function extractLayoutsFromZip(zip: JSZip): Promise<LayoutInfo[]> {
  const parser = new DOMParser()
  const masterRelsEntries = await resolveOrderedMasterRelsPaths(zip, parser)
  if (masterRelsEntries.length === 0) throw new Error('No slide master rels found')

  const layouts: LayoutInfo[] = []
  let flatIndex = 0
  for (const { masterIndex, masterRelsPath } of masterRelsEntries) {
    const masterRelsFile = zip.file(masterRelsPath)
    if (!masterRelsFile) continue
    const masterRelsXml = await masterRelsFile.async('string')
    const relsDoc = parser.parseFromString(masterRelsXml, 'text/xml')

    // Map rId → layout target from the master's rels.
    const layoutTargetsByRid = new Map<string, string>()
    const rels = relsDoc.getElementsByTagNameNS(NS_RELS, 'Relationship')
    for (let i = 0; i < rels.length; i++) {
      const rel = rels[i]!
      if (rel.getAttribute('Type') === LAYOUT_TYPE) {
        const target = rel.getAttribute('Target') ?? ''
        const rid = rel.getAttribute('Id')
        // Target is relative like "../slideLayouts/slideLayout1.xml"
        const resolved = target.replace('..', 'ppt')
        if (rid) layoutTargetsByRid.set(rid, resolved)
      }
    }

    // Order layouts by <p:sldLayoutIdLst> in the master XML — this is the
    // order Office.js's slideMasters[i].layouts enumerates, which add_slide's
    // identity lookup must match. PowerPoint writes master rels in a shuffled
    // (non-sequential) document order, so rels order is NOT a proxy for it.
    // Preserve each <p:sldLayoutId>'s original ordinal even if an intermediate
    // relationship cannot be resolved, so later layouts keep their true
    // layoutIndexInMaster. Fall back to rels document order ONLY when the
    // master part is unavailable or carries no <p:sldLayoutIdLst> entries.
    const layoutEntries: Array<{ layoutIndexInMaster: number; target: string }> = []
    let hasLayoutIdList = false
    const masterPath = masterRelsPath.replace('/_rels/', '/').replace(/\.rels$/, '')
    const masterFile = zip.file(masterPath)
    if (masterFile) {
      const masterDoc = parser.parseFromString(await masterFile.async('string'), 'text/xml')
      const sldLayoutIds = masterDoc.getElementsByTagNameNS(NS_P, 'sldLayoutId')
      if (sldLayoutIds.length > 0) {
        hasLayoutIdList = true
        for (let i = 0; i < sldLayoutIds.length; i++) {
          const rid = sldLayoutIds[i]!.getAttributeNS(NS_R, 'id')
          const target = rid ? layoutTargetsByRid.get(rid) : undefined
          if (target) layoutEntries.push({ layoutIndexInMaster: i, target })
        }
      }
    }
    if (!hasLayoutIdList) {
      let relOrdinal = 0
      for (let i = 0; i < rels.length; i++) {
        const rel = rels[i]!
        if (rel.getAttribute('Type') === LAYOUT_TYPE) {
          const target = rel.getAttribute('Target') ?? ''
          layoutEntries.push({ layoutIndexInMaster: relOrdinal++, target: target.replace('..', 'ppt') })
        }
      }
    }

    // Parse each layout XML for name, type, and placeholders
    for (const { layoutIndexInMaster, target } of layoutEntries) {
      const layoutFile = zip.file(target)
      if (!layoutFile) continue
      const layoutXml = await layoutFile.async('string')
      const doc = parser.parseFromString(layoutXml, 'text/xml')

      // Layout type from <p:sldLayout type="...">
      const sldLayout = doc.getElementsByTagNameNS(NS_P, 'sldLayout')[0]
      const layoutType = sldLayout?.getAttribute('type') ?? undefined

      // Name from <p:cSld name="...">
      const cSld = doc.getElementsByTagNameNS(NS_P, 'cSld')[0]
      const name = cSld?.getAttribute('name') ?? `Layout ${layoutIndexInMaster}`

      // Iterate shapes top-down, extract placeholder metadata
      const placeholders: PlaceholderInfo[] = []
      const shapes = doc.getElementsByTagNameNS(NS_P, 'sp')
      for (let j = 0; j < shapes.length; j++) {
        const shape = shapes[j]!
        const nvSpPr = shape.getElementsByTagNameNS(NS_P, 'nvSpPr')[0]
        if (!nvSpPr) continue
        const nvPr = nvSpPr.getElementsByTagNameNS(NS_P, 'nvPr')[0]
        if (!nvPr) continue
        const ph = nvPr.getElementsByTagNameNS(NS_P, 'ph')[0]
        if (!ph) continue // not a placeholder shape

        const phType = ph.getAttribute('type') || 'obj'

        // Skip utility placeholders — auto-filled by PowerPoint, not agent-relevant
        if (phType === 'sldNum' || phType === 'ftr' || phType === 'dt' || phType === 'hdr') continue

        const info: PlaceholderInfo = { type: phType }

        // Per ECMA-376, a placeholder without idx defaults to 0 (type-specific
        // placeholders like ctrTitle omit it).
        const idxStr = ph.getAttribute('idx')
        info.idx = idxStr ? Number.parseInt(idxStr, 10) : 0
        const szStr = ph.getAttribute('sz')
        if (szStr) info.sz = szStr

        // Shape name and description from <p:cNvPr>
        const cNvPr = nvSpPr.getElementsByTagNameNS(NS_P, 'cNvPr')[0]
        if (cNvPr) {
          const shapeName = cNvPr.getAttribute('name')
          if (shapeName) info.name = shapeName
          const descr = cNvPr.getAttribute('descr')
          if (descr) info.description = descr
        }

        // Position/size from <p:spPr><a:xfrm>
        const spPr = shape.getElementsByTagNameNS(NS_P, 'spPr')[0]
        const xfrm = spPr?.getElementsByTagNameNS(NS_A, 'xfrm')[0]
        if (xfrm) {
          const off = xfrm.getElementsByTagNameNS(NS_A, 'off')[0]
          const ext = xfrm.getElementsByTagNameNS(NS_A, 'ext')[0]
          if (off) {
            const x = off.getAttribute('x')
            const y = off.getAttribute('y')
            if (x) info.left = emuToPoints(Number.parseInt(x, 10))
            if (y) info.top = emuToPoints(Number.parseInt(y, 10))
          }
          if (ext) {
            const cx = ext.getAttribute('cx')
            const cy = ext.getAttribute('cy')
            if (cx) info.width = emuToPoints(Number.parseInt(cx, 10))
            if (cy) info.height = emuToPoints(Number.parseInt(cy, 10))
          }
        }

        placeholders.push(info)
      }

      layouts.push({
        index: flatIndex,
        masterIndex,
        layoutIndexInMaster,
        name,
        ...(layoutType ? { type: layoutType } : {}),
        placeholders,
      })
      flatIndex++
    }
  }

  return layouts
}

// ---------------------------------------------------------------------------
// Bulk text extraction from PPTX zip
// ---------------------------------------------------------------------------

export interface SlideText {
  slide: number
  title: string
  body: string[]
  notes?: string
}

/** Find all slide XML files in a zip, sorted by their filename number (fallback ordering). */
function filenameSortedSlideFiles(zip: JSZip): string[] {
  return Object.keys(zip.files)
    .filter((p) => /^ppt\/slides\/slide\d+\.xml$/.test(p))
    .sort((a, b) => {
      const na = parseInt(a.match(/slide(\d+)/)![1]!, 10)
      const nb = parseInt(b.match(/slide(\d+)/)![1]!, 10)
      return na - nb
    })
}

/** One slide in presentation display order, with its sldIdLst position. */
export interface OrderedSlide {
  /** Zero-based position within <p:sldIdLst>. */
  sldIdIndex: number
  /** Slide part path, always normalized to a `ppt/`-prefixed path. */
  slidePath: string
}

/**
 * Resolve slides in presentation display order via <p:sldIdLst> +
 * presentation.xml.rels. Returns entries (with their sldIdLst position) only
 * for rIds that resolve to a target. Empty when presentation.xml or its rels
 * are absent — callers decide how to fall back.
 *
 * Shared by orderedSlideFiles (text extraction) and resolveSlideToNotesMapping
 * (notes reads); both rely on identical slide ordering.
 */
export async function resolveOrderedSlidePaths(zip: JSZip, parser?: DOMParser): Promise<OrderedSlide[]> {
  const p = parser ?? new DOMParser()
  const presFile = zip.file('ppt/presentation.xml')
  const presRelsFile = zip.file('ppt/_rels/presentation.xml.rels')
  if (!presFile || !presRelsFile) return []

  const presDoc = p.parseFromString(await presFile.async('string'), 'text/xml')
  const presRelsDoc = p.parseFromString(await presRelsFile.async('string'), 'text/xml')

  // Build rId → slide path map (normalized to ppt/-prefixed)
  const rIdToTarget = new Map<string, string>()
  const rels = presRelsDoc.getElementsByTagNameNS(NS_RELS, 'Relationship')
  for (let i = 0; i < rels.length; i++) {
    const id = rels[i]!.getAttribute('Id')
    const target = rels[i]!.getAttribute('Target')
    if (id && target) rIdToTarget.set(id, target.startsWith('ppt/') ? target : `ppt/${target}`)
  }

  const ordered: OrderedSlide[] = []
  const sldIds = presDoc.getElementsByTagNameNS(NS_P, 'sldId')
  for (let idx = 0; idx < sldIds.length; idx++) {
    const rId = sldIds[idx]!.getAttributeNS(NS_R, 'id')
    if (!rId) continue
    const target = rIdToTarget.get(rId)
    if (target) ordered.push({ sldIdIndex: idx, slidePath: target })
  }
  return ordered
}

/**
 * Resolve slide file paths in presentation display order. Falls back to
 * filename order when presentation.xml / its rels are absent or yield nothing.
 */
async function orderedSlideFiles(zip: JSZip, parser: DOMParser): Promise<string[]> {
  const ordered = await resolveOrderedSlidePaths(zip, parser)
  return ordered.length > 0 ? ordered.map((o) => o.slidePath) : filenameSortedSlideFiles(zip)
}

/**
 * Extract plain text from all slides in a PPTX buffer.
 * Returns structured text with title/body classification and optional speaker notes.
 */
export async function extractDeckText(
  zipBuffer: Buffer,
  slideIndices?: number[] | null,
  includeNotes?: boolean,
): Promise<SlideText[]> {
  const zip = await JSZip.loadAsync(zipBuffer)
  const parser = new DOMParser()

  // Resolve slides in presentation display order (<p:sldIdLst>), not filename order.
  const slideFiles = await orderedSlideFiles(zip, parser)

  const results: SlideText[] = []
  const allowed = slideIndices ? new Set(slideIndices) : null

  for (let i = 0; i < slideFiles.length; i++) {
    if (allowed && !allowed.has(i)) continue

    const slideFile = slideFiles[i]!
    const slideNum = parseInt(slideFile.match(/slide(\d+)\.xml$/)![1]!, 10)
    const xmlStr = await zip.file(slideFile)!.async('string')
    const doc = parser.parseFromString(xmlStr, 'text/xml')

    let title = ''
    const body: string[] = []

    // Extract text from all shapes
    const shapes = doc.getElementsByTagNameNS(NS_P, 'sp')
    for (let j = 0; j < shapes.length; j++) {
      const shape = shapes[j]!

      // Check if this is a title placeholder
      let isTitle = false
      const nvSpPr = shape.getElementsByTagNameNS(NS_P, 'nvSpPr')
      if (nvSpPr.length > 0) {
        const phElements = nvSpPr[0]!.getElementsByTagNameNS(NS_P, 'ph')
        if (phElements.length > 0) {
          const phType = phElements[0]!.getAttribute('type')
          isTitle = phType === 'title' || phType === 'ctrTitle'
        }
      }

      // Extract text runs grouped by paragraph
      const txBody = shape.getElementsByTagNameNS(NS_P, 'txBody')
      if (txBody.length === 0) continue
      const paragraphs = txBody[0]!.getElementsByTagNameNS(NS_A, 'p')
      const lines: string[] = []
      for (let p = 0; p < paragraphs.length; p++) {
        const runs = paragraphs[p]!.getElementsByTagNameNS(NS_A, 't')
        const parts: string[] = []
        for (let r = 0; r < runs.length; r++) {
          const t = runs[r]!.textContent
          if (t) parts.push(t)
        }
        if (parts.length > 0) lines.push(parts.join(''))
      }

      const text = lines.join('\n').trim()
      if (!text) continue

      if (isTitle && !title) {
        title = text
      } else {
        body.push(text)
      }
    }

    // Extract table text
    const tables = doc.getElementsByTagNameNS(NS_A, 'tbl')
    for (let t = 0; t < tables.length; t++) {
      const rows = tables[t]!.getElementsByTagNameNS(NS_A, 'tr')
      const tableLines: string[] = []
      for (let r = 0; r < rows.length; r++) {
        const cells = rows[r]!.getElementsByTagNameNS(NS_A, 'tc')
        const cellTexts: string[] = []
        for (let c = 0; c < cells.length; c++) {
          const runs = cells[c]!.getElementsByTagNameNS(NS_A, 't')
          const parts: string[] = []
          for (let x = 0; x < runs.length; x++) {
            const txt = runs[x]!.textContent
            if (txt) parts.push(txt)
          }
          cellTexts.push(parts.join(''))
        }
        tableLines.push(cellTexts.join(' | '))
      }
      if (tableLines.length > 0) body.push(tableLines.join('\n'))
    }

    const entry: SlideText = { slide: i, title, body }

    // Speaker notes
    if (includeNotes) {
      const relsPath = `ppt/slides/_rels/slide${slideNum}.xml.rels`
      const relsFile = zip.file(relsPath)
      if (relsFile) {
        const relsXml = await relsFile.async('string')
        const relsDoc = parser.parseFromString(relsXml, 'text/xml')
        const rels = relsDoc.getElementsByTagName('Relationship')
        for (let r = 0; r < rels.length; r++) {
          const relType = rels[r]!.getAttribute('Type') || ''
          if (relType.endsWith('/notesSlide')) {
            const target = rels[r]!.getAttribute('Target') || ''
            // Target is relative like "../notesSlides/notesSlide1.xml"
            const notesPath = `ppt/notesSlides/${target.split('/').pop()}`
            const notesFile = zip.file(notesPath)
            if (notesFile) {
              const notesXml = await notesFile.async('string')
              const notesDoc = parser.parseFromString(notesXml, 'text/xml')
              const noteShapes = notesDoc.getElementsByTagNameNS(NS_P, 'sp')
              const noteTexts: string[] = []
              for (let ns = 0; ns < noteShapes.length; ns++) {
                // Skip the slide image placeholder in notes
                const nvSpPr2 = noteShapes[ns]!.getElementsByTagNameNS(NS_P, 'nvSpPr')
                if (nvSpPr2.length > 0) {
                  const ph2 = nvSpPr2[0]!.getElementsByTagNameNS(NS_P, 'ph')
                  if (ph2.length > 0) {
                    const phType2 = ph2[0]!.getAttribute('type')
                    if (
                      phType2 === 'sldImg' ||
                      phType2 === 'sldNum' ||
                      phType2 === 'dt' ||
                      phType2 === 'hdr' ||
                      phType2 === 'ftr'
                    )
                      continue
                  }
                }
                const txBody2 = noteShapes[ns]!.getElementsByTagNameNS(NS_P, 'txBody')
                if (txBody2.length === 0) continue
                const paragraphs2 = txBody2[0]!.getElementsByTagNameNS(NS_A, 'p')
                for (let p2 = 0; p2 < paragraphs2.length; p2++) {
                  const runs2 = paragraphs2[p2]!.getElementsByTagNameNS(NS_A, 't')
                  const parts2: string[] = []
                  for (let r2 = 0; r2 < runs2.length; r2++) {
                    const txt = runs2[r2]!.textContent
                    if (txt) parts2.push(txt)
                  }
                  if (parts2.length > 0) noteTexts.push(parts2.join(''))
                }
              }
              const notes = noteTexts.join('\n').trim()
              if (notes) entry.notes = notes
            }
            break
          }
        }
      }
    }

    results.push(entry)
  }

  return results
}
