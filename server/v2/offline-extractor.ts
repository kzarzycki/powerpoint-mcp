import { createHash } from 'node:crypto'
import { readFileSync } from 'node:fs'
import { DOMParser, type Document, type Element } from '@xmldom/xmldom'
import JSZip from 'jszip'
import { extractLayoutsFromZip, resolveOrderedSlidePaths } from '../xml-helpers.ts'
import {
  type Bounds,
  type ChartSummary,
  DEFAULT_COLOR_MAP,
  DEFAULT_THEME,
  type DeckModel,
  DeckModelSchema,
  type LayoutModel,
  normalizeHex,
  type ParagraphModel,
  type ResolvedColor,
  type ResolvedFill,
  type ResolvedTheme,
  resolveColorElement,
  type ShapeModel,
  type SlideModel,
  type TextModel,
  type TextRunModel,
} from './deck-model.ts'

const NS_P = 'http://schemas.openxmlformats.org/presentationml/2006/main'
const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main'
const NS_C = 'http://schemas.openxmlformats.org/drawingml/2006/chart'
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const NS_RELS = 'http://schemas.openxmlformats.org/package/2006/relationships'

const REL_TYPE_LAYOUT = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout'
const REL_TYPE_MASTER = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster'
const REL_TYPE_THEME = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme'
const REL_TYPE_NOTES = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide'
const REL_TYPE_CHART = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart'

const EMU_PER_PT = 12_700
const MAX_ZIP_ENTRIES = 2_000
const MAX_ZIP_UNCOMPRESSED_BYTES = 100 * 1024 * 1024 // 100 MiB

function emuToPt(emu: number): number {
  return Math.round((emu / EMU_PER_PT) * 100) / 100
}

function sha256(parts: Array<string | Buffer>): string {
  const h = createHash('sha256')
  for (const part of parts) {
    h.update(part)
    h.update('\0')
  }
  return h.digest('hex').slice(0, 16)
}

function normalizeTargetPath(basePartPath: string, target: string): string {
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

interface RelEntry {
  id: string
  type: string
  target: string
}

async function readRels(zip: JSZip, partPath: string, parser: DOMParser): Promise<RelEntry[]> {
  const f = zip.file(relsPathFor(partPath))
  if (!f) return []
  const xml = await f.async('string')
  const doc = parser.parseFromString(xml, 'text/xml')
  const rels = doc.getElementsByTagNameNS(NS_RELS, 'Relationship')
  const out: RelEntry[] = []
  for (let i = 0; i < rels.length; i++) {
    const el = rels[i]!
    const id = el.getAttribute('Id') ?? ''
    const type = el.getAttribute('Type') ?? ''
    const target = el.getAttribute('Target') ?? ''
    if (id && target) {
      out.push({ id, type, target: normalizeTargetPath(partPath, target) })
    }
  }
  return out
}

export async function validateZipLimits(zip: JSZip): Promise<void> {
  const entries = Object.values(zip.files).filter((f) => !f.dir)
  if (entries.length > MAX_ZIP_ENTRIES) {
    throw new Error(`PPTX exceeds maximum entry count (${entries.length} > ${MAX_ZIP_ENTRIES})`)
  }
  let totalBytes = 0
  for (const entry of entries) {
    const data = await entry.async('uint8array')
    totalBytes += data.byteLength
    if (totalBytes > MAX_ZIP_UNCOMPRESSED_BYTES) {
      throw new Error(`PPTX exceeds maximum uncompressed size (> ${MAX_ZIP_UNCOMPRESSED_BYTES} bytes)`)
    }
  }
}

function parseColorMap(masterDoc: Document): Record<string, string> {
  const map = { ...DEFAULT_COLOR_MAP }
  const clrMap = masterDoc.getElementsByTagNameNS(NS_P, 'clrMap')[0]
  if (!clrMap) return map
  for (const key of Object.keys(DEFAULT_COLOR_MAP)) {
    const val = clrMap.getAttribute(key)
    if (val) map[key] = val
  }
  return map
}

function parseThemeXml(
  themeXml: string,
  masterIndex: number,
  colorMap: Record<string, string>,
  parser: DOMParser,
): ResolvedTheme {
  const doc = parser.parseFromString(themeXml, 'text/xml')
  const clrScheme = doc.getElementsByTagNameNS(NS_A, 'clrScheme')[0]
  const colors: Record<string, string> = { ...DEFAULT_THEME.colors }
  if (clrScheme) {
    for (let i = 0; i < clrScheme.childNodes.length; i++) {
      const node = clrScheme.childNodes[i] as Element
      if (node.nodeType !== 1 || !node.localName) continue
      const resolved = resolveColorElement(node, DEFAULT_THEME)
      if (resolved.status === 'resolved') {
        colors[node.localName] = resolved.hex
      }
    }
  }
  const fontScheme = doc.getElementsByTagNameNS(NS_A, 'fontScheme')[0]
  const majorLatin = fontScheme?.getElementsByTagNameNS(NS_A, 'majorFont')[0]?.getElementsByTagNameNS(NS_A, 'latin')[0]
  const minorLatin = fontScheme?.getElementsByTagNameNS(NS_A, 'minorFont')[0]?.getElementsByTagNameNS(NS_A, 'latin')[0]

  return {
    name: clrScheme?.getAttribute('name') ?? 'Office Theme',
    masterIndex,
    colors,
    colorMap,
    fonts: {
      major: majorLatin?.getAttribute('typeface') || DEFAULT_THEME.fonts.major,
      minor: minorLatin?.getAttribute('typeface') || DEFAULT_THEME.fonts.minor,
    },
  }
}

function parseFillElement(container: Element | undefined, theme: ResolvedTheme): ResolvedFill {
  if (!container) return { kind: 'inherited' }

  for (let i = 0; i < container.childNodes.length; i++) {
    const child = container.childNodes[i] as Element
    if (child.nodeType !== 1) continue
    if (child.localName === 'noFill') return { kind: 'none' }
    if (child.localName === 'solidFill') {
      return { kind: 'solid', color: resolveColorElement(child, theme) }
    }
    if (child.localName === 'gradFill') {
      const firstStop = child.getElementsByTagNameNS(NS_A, 'gs')[0]
      return {
        kind: 'gradient',
        ...(firstStop ? { resolvedColor: resolveColorElement(firstStop, theme) } : {}),
      }
    }
    if (child.localName === 'blipFill') return { kind: 'picture' }
    if (child.localName === 'pattFill') {
      const fgClr = child.getElementsByTagNameNS(NS_A, 'fgClr')[0]
      return {
        kind: 'pattern',
        ...(fgClr ? { resolvedColor: resolveColorElement(fgClr, theme) } : {}),
      }
    }
  }
  return { kind: 'inherited' }
}

function parseBackground(doc: Document | null, theme: ResolvedTheme): ResolvedFill {
  if (!doc) return { kind: 'inherited' }
  const bg = doc.getElementsByTagNameNS(NS_P, 'bg')[0]
  if (!bg) return { kind: 'inherited' }
  const bgPr = bg.getElementsByTagNameNS(NS_P, 'bgPr')[0]
  if (bgPr) return parseFillElement(bgPr, theme)
  const bgRef = bg.getElementsByTagNameNS(NS_P, 'bgRef')[0]
  if (bgRef) return { kind: 'solid', color: resolveColorElement(bgRef, theme) }
  return { kind: 'inherited' }
}

function resolveFontTypeface(raw: string | null | undefined, theme: ResolvedTheme): string | undefined {
  if (!raw) return undefined
  if (raw === '+mj-lt' || raw === '+mj-ea' || raw === '+mj-cs') return theme.fonts.major
  if (raw === '+mn-lt' || raw === '+mn-ea' || raw === '+mn-cs') return theme.fonts.minor
  return raw
}

function parseBounds(spPr: Element | undefined): { bounds?: Bounds; rotationDeg: number } {
  if (!spPr) return { rotationDeg: 0 }
  const xfrm = spPr.getElementsByTagNameNS(NS_A, 'xfrm')[0]
  if (!xfrm) return { rotationDeg: 0 }
  const rotAttr = xfrm.getAttribute('rot')
  const rotationDeg = rotAttr ? Math.round((Number.parseInt(rotAttr, 10) / 60_000) * 100) / 100 : 0
  const off = xfrm.getElementsByTagNameNS(NS_A, 'off')[0]
  const ext = xfrm.getElementsByTagNameNS(NS_A, 'ext')[0]
  if (!off || !ext) return { rotationDeg }
  const x = Number.parseInt(off.getAttribute('x') ?? '0', 10)
  const y = Number.parseInt(off.getAttribute('y') ?? '0', 10)
  const cx = Number.parseInt(ext.getAttribute('cx') ?? '0', 10)
  const cy = Number.parseInt(ext.getAttribute('cy') ?? '0', 10)
  return {
    bounds: { left: emuToPt(x), top: emuToPt(y), width: emuToPt(cx), height: emuToPt(cy) },
    rotationDeg,
  }
}

function parseLine(spPr: Element | undefined, theme: ResolvedTheme): ShapeModel['line'] {
  if (!spPr) return undefined
  const ln = spPr.getElementsByTagNameNS(NS_A, 'ln')[0]
  if (!ln) return undefined
  if (ln.getElementsByTagNameNS(NS_A, 'noFill').length > 0) return undefined
  const wAttr = ln.getAttribute('w')
  const widthPt = wAttr ? emuToPt(Number.parseInt(wAttr, 10)) : undefined
  const solid = ln.getElementsByTagNameNS(NS_A, 'solidFill')[0]
  const color = solid ? resolveColorElement(solid, theme) : undefined
  if (widthPt === undefined && !color) return undefined
  return { ...(widthPt !== undefined ? { widthPt } : {}), ...(color ? { color } : {}) }
}

function parseTextBody(
  txBody: Element | undefined,
  theme: ResolvedTheme,
  defaultColor: ResolvedColor,
  defaultFontSizePt?: number,
  defaultFontFamily?: string,
): TextModel | undefined {
  if (!txBody) return undefined
  const bodyPr = txBody.getElementsByTagNameNS(NS_A, 'bodyPr')[0]
  let marginsPt: TextModel['marginsPt']
  let wrap: boolean | undefined
  let autoFit: TextModel['autoFit']
  if (bodyPr) {
    const lIns = bodyPr.getAttribute('lIns')
    const rIns = bodyPr.getAttribute('rIns')
    const tIns = bodyPr.getAttribute('tIns')
    const bIns = bodyPr.getAttribute('bIns')
    marginsPt = {
      left: lIns ? emuToPt(Number.parseInt(lIns, 10)) : 7.2,
      right: rIns ? emuToPt(Number.parseInt(rIns, 10)) : 7.2,
      top: tIns ? emuToPt(Number.parseInt(tIns, 10)) : 3.6,
      bottom: bIns ? emuToPt(Number.parseInt(bIns, 10)) : 3.6,
    }
    const wrapAttr = bodyPr.getAttribute('wrap')
    if (wrapAttr === 'none') wrap = false
    else if (wrapAttr === 'square') wrap = true

    if (bodyPr.getElementsByTagNameNS(NS_A, 'noAutofit').length > 0) autoFit = 'none'
    else if (bodyPr.getElementsByTagNameNS(NS_A, 'normAutofit').length > 0) autoFit = 'normal'
    else if (bodyPr.getElementsByTagNameNS(NS_A, 'spAutoFit').length > 0) autoFit = 'shape'
    else autoFit = 'unknown'
  }

  const pElems = txBody.getElementsByTagNameNS(NS_A, 'p')
  const paragraphs: ParagraphModel[] = []
  const paraTexts: string[] = []

  for (let i = 0; i < pElems.length; i++) {
    const p = pElems[i]!
    const pPr = p.getElementsByTagNameNS(NS_A, 'pPr')[0]
    const level = pPr?.getAttribute('lvl') ? Number.parseInt(pPr.getAttribute('lvl')!, 10) : 0
    const alignment = pPr?.getAttribute('algn') ?? undefined
    const defRPr = pPr?.getElementsByTagNameNS(NS_A, 'defRPr')[0]
    const defSz = defRPr?.getAttribute('sz') ? Number.parseInt(defRPr.getAttribute('sz')!, 10) / 100 : defaultFontSizePt
    const defLatin = defRPr?.getElementsByTagNameNS(NS_A, 'latin')[0]?.getAttribute('typeface')
    const defFont = resolveFontTypeface(defLatin, theme) ?? defaultFontFamily ?? theme.fonts.minor
    const defSolid = defRPr?.getElementsByTagNameNS(NS_A, 'solidFill')[0]
    const defClr = defSolid ? resolveColorElement(defSolid, theme) : defaultColor

    const runs: TextRunModel[] = []
    let pText = ''
    for (let j = 0; j < p.childNodes.length; j++) {
      const child = p.childNodes[j] as Element
      if (child.nodeType !== 1) continue
      if (child.localName === 'br') {
        pText += '\n'
        continue
      }
      if (child.localName !== 'r' && child.localName !== 'fld') continue
      const tEl = child.getElementsByTagNameNS(NS_A, 't')[0]
      const runText = tEl?.textContent ?? ''
      pText += runText

      const rPr = child.getElementsByTagNameNS(NS_A, 'rPr')[0]
      const szAttr = rPr?.getAttribute('sz')
      const fontSizePt = szAttr ? Number.parseInt(szAttr, 10) / 100 : defSz
      const latin = rPr?.getElementsByTagNameNS(NS_A, 'latin')[0]?.getAttribute('typeface')
      const fontFamily = resolveFontTypeface(latin, theme) ?? defFont
      const bold = rPr?.getAttribute('b') === '1' ? true : rPr?.getAttribute('b') === '0' ? false : undefined
      const italic = rPr?.getAttribute('i') === '1' ? true : rPr?.getAttribute('i') === '0' ? false : undefined
      const solidFill = rPr?.getElementsByTagNameNS(NS_A, 'solidFill')[0]
      const color = solidFill ? resolveColorElement(solidFill, theme) : defClr

      runs.push({
        text: runText,
        ...(fontFamily ? { fontFamily } : {}),
        ...(fontSizePt !== undefined ? { fontSizePt } : {}),
        ...(bold !== undefined ? { bold } : {}),
        ...(italic !== undefined ? { italic } : {}),
        color,
      })
    }

    paragraphs.push({
      text: pText,
      level,
      ...(alignment ? { alignment } : {}),
      runs,
    })
    paraTexts.push(pText)
  }

  return {
    fullText: paraTexts.join('\n'),
    paragraphs,
    ...(marginsPt ? { marginsPt } : {}),
    ...(wrap !== undefined ? { wrap } : {}),
    ...(autoFit ? { autoFit } : {}),
  }
}

function parseChartXml(chartXml: string, parser: DOMParser): ChartSummary {
  try {
    const doc = parser.parseFromString(chartXml, 'text/xml')
    const plotArea = doc.getElementsByTagNameNS(NS_C, 'plotArea')[0]
    let chartType = 'unknown'
    if (plotArea) {
      for (let i = 0; i < plotArea.childNodes.length; i++) {
        const node = plotArea.childNodes[i] as Element
        if (node.nodeType === 1 && node.localName?.endsWith('Chart')) {
          chartType = node.localName
          break
        }
      }
    }

    const titleEl = doc.getElementsByTagNameNS(NS_C, 'title')[0]
    const titleTexts: string[] = []
    if (titleEl) {
      const tNodes = titleEl.getElementsByTagNameNS(NS_A, 't')
      for (let i = 0; i < tNodes.length; i++) {
        if (tNodes[i]!.textContent) titleTexts.push(tNodes[i]!.textContent!)
      }
    }

    const serNodes = doc.getElementsByTagNameNS(NS_C, 'ser')
    let categories: string[] = []
    const series: ChartSummary['series'] = []

    for (let i = 0; i < serNodes.length; i++) {
      const ser = serNodes[i]!
      const txEl = ser.getElementsByTagNameNS(NS_C, 'tx')[0]
      const serName =
        txEl?.getElementsByTagNameNS(NS_C, 'v')[0]?.textContent ??
        txEl?.getElementsByTagNameNS(NS_C, 't')[0]?.textContent ??
        `Series ${i + 1}`

      if (i === 0) {
        const catEl = ser.getElementsByTagNameNS(NS_C, 'cat')[0]
        if (catEl) {
          const pts = catEl.getElementsByTagNameNS(NS_C, 'pt')
          const cats: string[] = []
          for (let j = 0; j < pts.length; j++) {
            const v = pts[j]!.getElementsByTagNameNS(NS_C, 'v')[0]?.textContent ?? ''
            cats.push(v)
          }
          categories = cats
        }
      }

      const valEl = ser.getElementsByTagNameNS(NS_C, 'val')[0]
      const values: Array<number | null> = []
      if (valEl) {
        const pts = valEl.getElementsByTagNameNS(NS_C, 'pt')
        for (let j = 0; j < pts.length; j++) {
          const raw = pts[j]!.getElementsByTagNameNS(NS_C, 'v')[0]?.textContent ?? ''
          const num = Number(raw)
          values.push(Number.isFinite(num) ? num : null)
        }
      }
      series.push({ name: serName, values })
    }

    return {
      chartType,
      ...(titleTexts.length > 0 ? { title: titleTexts.join('') } : {}),
      categories,
      series,
    }
  } catch (err) {
    return {
      chartType: 'unknown',
      categories: [],
      series: [],
      parseError: err instanceof Error ? err.message : String(err),
    }
  }
}

export async function extractDeckModelFromZip(
  zip: JSZip,
  options?: { filePath?: string; source?: 'live' | 'file' },
): Promise<DeckModel> {
  await validateZipLimits(zip)
  const parser = new DOMParser()

  // 1. Slide dimensions from presentation.xml
  let slideWidth = 960
  let slideHeight = 540
  const presXml = (await zip.file('ppt/presentation.xml')?.async('string')) ?? ''
  if (presXml) {
    const presDoc = parser.parseFromString(presXml, 'text/xml')
    const sldSz = presDoc.getElementsByTagNameNS(NS_P, 'sldSz')[0]
    if (sldSz) {
      const cx = Number.parseInt(sldSz.getAttribute('cx') ?? '0', 10)
      const cy = Number.parseInt(sldSz.getAttribute('cy') ?? '0', 10)
      if (cx > 0) slideWidth = emuToPt(cx)
      if (cy > 0) slideHeight = emuToPt(cy)
    }
  }

  // 2. Discover masters & per-master themes
  const presRels = await readRels(zip, 'ppt/presentation.xml', parser)
  const masterPaths = presRels.filter((r) => r.type === REL_TYPE_MASTER).map((r) => r.target)
  if (masterPaths.length === 0) {
    const fallbackMasters = Object.keys(zip.files)
      .filter((p) => /^ppt\/slideMasters\/slideMaster\d+\.xml$/.test(p))
      .sort()
    masterPaths.push(...fallbackMasters)
  }

  const masterIndexByPath = new Map<string, number>()
  const masterDocs = new Map<string, { doc: Document; xml: string }>()
  const masterThemeXml = new Map<string, string>()
  const themes: ResolvedTheme[] = []

  for (let m = 0; m < masterPaths.length; m++) {
    const mPath = masterPaths[m]!
    masterIndexByPath.set(mPath, m)
    const mXml = (await zip.file(mPath)?.async('string')) ?? ''
    const mDoc = mXml ? parser.parseFromString(mXml, 'text/xml') : null
    if (mDoc) masterDocs.set(mPath, { doc: mDoc, xml: mXml })
    const colorMap = mDoc ? parseColorMap(mDoc) : { ...DEFAULT_COLOR_MAP }

    const mRels = await readRels(zip, mPath, parser)
    const themeRel = mRels.find((r) => r.type === REL_TYPE_THEME)
    const fallbackThemePath = Object.keys(zip.files).find((p) => /^ppt\/theme\/theme\d+\.xml$/.test(p))
    const themePath = themeRel?.target ?? fallbackThemePath
    const themeXml = themePath ? ((await zip.file(themePath)?.async('string')) ?? '') : ''
    masterThemeXml.set(mPath, themeXml)
    if (themeXml) {
      themes.push(parseThemeXml(themeXml, m, colorMap, parser))
    } else {
      themes.push({ ...DEFAULT_THEME, masterIndex: m, colorMap })
    }
  }

  if (themes.length === 0) {
    const fallbackThemePath = Object.keys(zip.files).find((p) => /^ppt\/theme\/theme\d+\.xml$/.test(p))
    const themeXml = fallbackThemePath ? ((await zip.file(fallbackThemePath)?.async('string')) ?? '') : ''
    themes.push(themeXml ? parseThemeXml(themeXml, 0, { ...DEFAULT_COLOR_MAP }, parser) : { ...DEFAULT_THEME })
  }
  const primaryTheme = themes[0]!

  // 3. Extract layouts (reusing PR #174's sldLayoutIdLst + CH06 fixes)
  let layouts: LayoutModel[] = []
  try {
    const rawLayouts = await extractLayoutsFromZip(zip)
    layouts = rawLayouts.map((l) => ({
      index: l.index,
      masterIndex: l.masterIndex,
      layoutIndexInMaster: l.layoutIndexInMaster,
      name: l.name,
      ...(l.type ? { type: l.type } : {}),
      placeholders: l.placeholders.map((ph) => ({
        type: ph.type,
        idx: ph.idx ?? 0,
        ...(ph.name ? { name: ph.name } : {}),
        ...(ph.description ? { description: ph.description } : {}),
        ...(ph.left !== undefined && ph.top !== undefined && ph.width !== undefined && ph.height !== undefined
          ? { bounds: { left: ph.left, top: ph.top, width: ph.width, height: ph.height } }
          : {}),
      })),
    }))
  } catch {
    layouts = []
  }

  // 4. Extract slides in presentation order (1-based)
  const orderedSlides = await resolveOrderedSlidePaths(zip, parser)
  const slides: SlideModel[] = []
  const slideUsageByLayoutName = new Map<string, number[]>()

  for (let idx = 0; idx < orderedSlides.length; idx++) {
    const entry = orderedSlides[idx]!
    const slideNumber = idx + 1
    const slideXml = (await zip.file(entry.slidePath)?.async('string')) ?? ''
    if (!slideXml) continue
    const slideDoc = parser.parseFromString(slideXml, 'text/xml')
    const sldEl = slideDoc.getElementsByTagNameNS(NS_P, 'sld')[0]
    const hidden = sldEl?.getAttribute('show') === '0'

    // Resolve layout & master for this slide
    const slideRels = await readRels(zip, entry.slidePath, parser)
    const layoutRel = slideRels.find((r) => r.type === REL_TYPE_LAYOUT)
    const layoutXml = layoutRel ? ((await zip.file(layoutRel.target)?.async('string')) ?? '') : ''
    const layoutDoc = layoutXml ? parser.parseFromString(layoutXml, 'text/xml') : null
    const layoutName = layoutDoc?.getElementsByTagNameNS(NS_P, 'cSld')[0]?.getAttribute('name') ?? 'Unknown'

    let masterPath = masterPaths[0]
    if (layoutRel) {
      const lRels = await readRels(zip, layoutRel.target, parser)
      const mRel = lRels.find((r) => r.type === REL_TYPE_MASTER)
      if (mRel) masterPath = mRel.target
    }
    const masterIndex = (masterPath ? masterIndexByPath.get(masterPath) : undefined) ?? 0
    const theme = themes[masterIndex] ?? primaryTheme
    const masterDocEntry = masterPath ? masterDocs.get(masterPath) : undefined

    // Record layout usage (1-based)
    const usedList = slideUsageByLayoutName.get(layoutName) ?? []
    usedList.push(slideNumber)
    slideUsageByLayoutName.set(layoutName, usedList)

    // Background inheritance: slide -> layout -> master -> theme bg1
    let background = parseBackground(slideDoc, theme)
    if (background.kind === 'inherited') background = parseBackground(layoutDoc, theme)
    if (background.kind === 'inherited') background = parseBackground(masterDocEntry?.doc ?? null, theme)
    if (background.kind === 'inherited') {
      const bgHex = theme.colors[theme.colorMap.bg1 ?? 'lt1'] ?? '#FFFFFF'
      background = { kind: 'solid', color: { status: 'resolved', hex: bgHex } }
    }

    // Build placeholder bounds fallback map from layout XML
    const layoutPhBounds = new Map<string, Bounds>()
    if (layoutDoc) {
      const layoutSps = layoutDoc.getElementsByTagNameNS(NS_P, 'sp')
      for (let i = 0; i < layoutSps.length; i++) {
        const sp = layoutSps[i]!
        const ph = sp.getElementsByTagNameNS(NS_P, 'ph')[0]
        if (!ph) continue
        const phIdx = ph.getAttribute('idx') ?? '0'
        const phType = ph.getAttribute('type') ?? 'obj'
        const spPr = sp.getElementsByTagNameNS(NS_P, 'spPr')[0]
        const { bounds } = parseBounds(spPr)
        if (bounds) {
          layoutPhBounds.set(`idx:${phIdx}`, bounds)
          layoutPhBounds.set(`type:${phType}`, bounds)
        }
      }
    }

    // Default text color from theme tx1
    const defaultTextHex = theme.colors[theme.colorMap.tx1 ?? 'dk1'] ?? '#000000'
    const defaultTextColor: ResolvedColor = { status: 'resolved', hex: defaultTextHex }

    // Walk spTree children (preserving z-order, flattening groups)
    const spTree = slideDoc.getElementsByTagNameNS(NS_P, 'spTree')[0]
    const shapes: ShapeModel[] = []
    let zOrder = 0

    const collectShapes = async (parent: Element, groupId?: string, offsetX = 0, offsetY = 0): Promise<void> => {
      for (let i = 0; i < parent.childNodes.length; i++) {
        const node = parent.childNodes[i] as Element
        if (node.nodeType !== 1) continue
        const local = node.localName

        if (local === 'grpSp') {
          const grpNv = node.getElementsByTagNameNS(NS_P, 'cNvPr')[0]
          const gId = grpNv?.getAttribute('id') ?? `group-${zOrder}`
          const grpSpPr = node.getElementsByTagNameNS(NS_P, 'grpSpPr')[0]
          const xfrm = grpSpPr?.getElementsByTagNameNS(NS_A, 'xfrm')[0]
          const off = xfrm?.getElementsByTagNameNS(NS_A, 'off')[0]
          const chOff = xfrm?.getElementsByTagNameNS(NS_A, 'chOff')[0]
          const dx =
            off && chOff ? emuToPt(Number(off.getAttribute('x') ?? 0) - Number(chOff.getAttribute('x') ?? 0)) : 0
          const dy =
            off && chOff ? emuToPt(Number(off.getAttribute('y') ?? 0) - Number(chOff.getAttribute('y') ?? 0)) : 0
          await collectShapes(node, gId, offsetX + dx, offsetY + dy)
          continue
        }

        if (local === 'sp' || local === 'cxnSp') {
          const nv = node.getElementsByTagNameNS(NS_P, 'nvSpPr')[0] ?? node.getElementsByTagNameNS(NS_P, 'nvCxnSpPr')[0]
          const cNvPr = nv?.getElementsByTagNameNS(NS_P, 'cNvPr')[0]
          const id = cNvPr?.getAttribute('id') ?? String(zOrder)
          const name = cNvPr?.getAttribute('name') ?? `Shape ${id}`
          const nvPr = nv?.getElementsByTagNameNS(NS_P, 'nvPr')[0]
          const ph = nvPr?.getElementsByTagNameNS(NS_P, 'ph')[0]
          const placeholder = ph
            ? {
                type: ph.getAttribute('type') || 'obj',
                idx: ph.getAttribute('idx') ? Number.parseInt(ph.getAttribute('idx')!, 10) : 0,
              }
            : undefined

          const spPr = node.getElementsByTagNameNS(NS_P, 'spPr')[0]
          const { bounds: ownBounds, rotationDeg } = parseBounds(spPr)
          const inheritedBounds = placeholder
            ? (layoutPhBounds.get(`idx:${placeholder.idx}`) ?? layoutPhBounds.get(`type:${placeholder.type}`))
            : undefined
          const rawBounds = ownBounds ?? inheritedBounds ?? { left: 0, top: 0, width: 0, height: 0 }
          const bounds: Bounds = {
            left: Math.round((rawBounds.left + offsetX) * 100) / 100,
            top: Math.round((rawBounds.top + offsetY) * 100) / 100,
            width: rawBounds.width,
            height: rawBounds.height,
          }

          const isTxBox = nv?.getElementsByTagNameNS(NS_P, 'cNvSpPr')[0]?.getAttribute('txBox') === '1'
          const shapeType: ShapeModel['type'] =
            local === 'cxnSp' ? 'line' : placeholder ? 'placeholder' : isTxBox ? 'textbox' : 'shape'

          const fill = parseFillElement(spPr, theme)
          const line = parseLine(spPr, theme)
          const txBody = node.getElementsByTagNameNS(NS_P, 'txBody')[0]
          const defaultFont =
            placeholder?.type === 'title' || placeholder?.type === 'ctrTitle' ? theme.fonts.major : theme.fonts.minor
          const text = parseTextBody(txBody, theme, defaultTextColor, undefined, defaultFont)

          shapes.push({
            id,
            name,
            type: shapeType,
            ...(placeholder ? { placeholder } : {}),
            bounds,
            rotationDeg,
            zOrder: zOrder++,
            ...(groupId ? { groupId } : {}),
            fill,
            ...(line ? { line } : {}),
            ...(text ? { text } : {}),
          })
          continue
        }

        if (local === 'pic') {
          const cNvPr = node.getElementsByTagNameNS(NS_P, 'cNvPr')[0]
          const id = cNvPr?.getAttribute('id') ?? String(zOrder)
          const name = cNvPr?.getAttribute('name') ?? `Picture ${id}`
          const spPr = node.getElementsByTagNameNS(NS_P, 'spPr')[0]
          const { bounds: ownBounds, rotationDeg } = parseBounds(spPr)
          const rawBounds = ownBounds ?? { left: 0, top: 0, width: 0, height: 0 }
          shapes.push({
            id,
            name,
            type: 'picture',
            bounds: {
              left: Math.round((rawBounds.left + offsetX) * 100) / 100,
              top: Math.round((rawBounds.top + offsetY) * 100) / 100,
              width: rawBounds.width,
              height: rawBounds.height,
            },
            rotationDeg,
            zOrder: zOrder++,
            ...(groupId ? { groupId } : {}),
            fill: { kind: 'picture' },
          })
          continue
        }

        if (local === 'graphicFrame') {
          const cNvPr = node.getElementsByTagNameNS(NS_P, 'cNvPr')[0]
          const id = cNvPr?.getAttribute('id') ?? String(zOrder)
          const name = cNvPr?.getAttribute('name') ?? `Graphic ${id}`
          const xfrm = node.getElementsByTagNameNS(NS_P, 'xfrm')[0]
          const off = xfrm?.getElementsByTagNameNS(NS_A, 'off')[0]
          const ext = xfrm?.getElementsByTagNameNS(NS_A, 'ext')[0]
          const bounds: Bounds = {
            left: Math.round(((off ? emuToPt(Number(off.getAttribute('x') ?? 0)) : 0) + offsetX) * 100) / 100,
            top: Math.round(((off ? emuToPt(Number(off.getAttribute('y') ?? 0)) : 0) + offsetY) * 100) / 100,
            width: ext ? emuToPt(Number(ext.getAttribute('cx') ?? 0)) : 0,
            height: ext ? emuToPt(Number(ext.getAttribute('cy') ?? 0)) : 0,
          }

          const tbl = node.getElementsByTagNameNS(NS_A, 'tbl')[0]
          const chartRef = node.getElementsByTagNameNS(NS_C, 'chart')[0]
          if (tbl) {
            const trNodes = tbl.getElementsByTagNameNS(NS_A, 'tr')
            const cells: string[][] = []
            let cols = 0
            for (let r = 0; r < trNodes.length; r++) {
              const tcNodes = trNodes[r]!.getElementsByTagNameNS(NS_A, 'tc')
              cols = Math.max(cols, tcNodes.length)
              const row: string[] = []
              for (let c = 0; c < tcNodes.length; c++) {
                const tNodes = tcNodes[c]!.getElementsByTagNameNS(NS_A, 't')
                const parts: string[] = []
                for (let k = 0; k < tNodes.length; k++) parts.push(tNodes[k]!.textContent ?? '')
                row.push(parts.join(''))
              }
              cells.push(row)
            }
            shapes.push({
              id,
              name,
              type: 'table',
              bounds,
              rotationDeg: 0,
              zOrder: zOrder++,
              ...(groupId ? { groupId } : {}),
              fill: { kind: 'none' },
              table: { rows: trNodes.length, cols, cells },
            })
          } else if (chartRef) {
            const rId = chartRef.getAttributeNS(NS_R, 'id')
            const rel = slideRels.find((r) => r.id === rId && r.type === REL_TYPE_CHART)
            const chartXml = rel ? ((await zip.file(rel.target)?.async('string')) ?? '') : ''
            const chart: ChartSummary = chartXml
              ? parseChartXml(chartXml, parser)
              : { chartType: 'unknown', categories: [], series: [], parseError: 'Missing chart part' }
            shapes.push({
              id,
              name,
              type: 'chart',
              bounds,
              rotationDeg: 0,
              zOrder: zOrder++,
              ...(groupId ? { groupId } : {}),
              fill: { kind: 'none' },
              chart,
            })
          }
        }
      }
    }

    if (spTree) {
      await collectShapes(spTree)
    }

    // Speaker notes
    let notes: string | undefined
    const notesRel = slideRels.find((r) => r.type === REL_TYPE_NOTES)
    const notesXml = notesRel ? ((await zip.file(notesRel.target)?.async('string')) ?? '') : ''
    if (notesXml) {
      const notesDoc = parser.parseFromString(notesXml, 'text/xml')
      const spNodes = notesDoc.getElementsByTagNameNS(NS_P, 'sp')
      const noteLines: string[] = []
      for (let i = 0; i < spNodes.length; i++) {
        const ph = spNodes[i]!.getElementsByTagNameNS(NS_P, 'ph')[0]
        if (ph?.getAttribute('type') === 'body') {
          const pNodes = spNodes[i]!.getElementsByTagNameNS(NS_A, 'p')
          for (let j = 0; j < pNodes.length; j++) {
            const tNodes = pNodes[j]!.getElementsByTagNameNS(NS_A, 't')
            const lineParts: string[] = []
            for (let k = 0; k < tNodes.length; k++) lineParts.push(tNodes[k]!.textContent ?? '')
            noteLines.push(lineParts.join(''))
          }
        }
      }
      const joined = noteLines.join('\n').trim()
      if (joined) notes = joined
    }

    // Composite content hash covering slide + layout + master + theme + referenced media/charts
    const assetDigests: Array<string | Buffer> = [
      slideXml,
      layoutXml,
      masterDocEntry?.xml ?? '',
      (masterPath ? masterThemeXml.get(masterPath) : '') ?? '',
      notesXml,
    ]
    for (const rel of slideRels) {
      if (rel.type.includes('/image') || rel.type === REL_TYPE_CHART) {
        const f = zip.file(rel.target)
        if (f) assetDigests.push(Buffer.from(await f.async('uint8array')))
      }
    }

    slides.push({
      slide: slideNumber,
      id: `slide-${slideNumber}`,
      layout: layoutName,
      masterIndex,
      hidden,
      background,
      shapes,
      ...(notes ? { notes } : {}),
      contentHash: sha256(assetDigests),
    })
  }

  for (const layout of layouts) {
    const used = slideUsageByLayoutName.get(layout.name)
    if (used && used.length > 0) layout.usedBySlides = used
  }

  const deckRevision = sha256([presXml, ...slides.map((s) => s.contentHash ?? '')])

  return DeckModelSchema.parse({
    source: options?.source ?? 'file',
    ...(options?.filePath ? { filePath: options.filePath } : {}),
    revision: deckRevision,
    slideWidth,
    slideHeight,
    themes,
    theme: primaryTheme,
    layouts,
    slides,
  })
}

export async function extractDeckModelFromFile(filePath: string): Promise<DeckModel> {
  const buf = readFileSync(filePath)
  const zip = await JSZip.loadAsync(buf)
  return extractDeckModelFromZip(zip, { filePath, source: 'file' })
}

// ---------------------------------------------------------------------------
// Synthetic valid ECMA-376 .pptx builder (for golden decks & offline E2E)
// ---------------------------------------------------------------------------

export interface SyntheticShapeSpec {
  id: string
  name: string
  left: number
  top: number
  width: number
  height: number
  fillHex?: string
  noFill?: boolean
  text?: string
  fontFamily?: string
  fontSizePt?: number
  fontColorHex?: string
  bold?: boolean
  rotationDeg?: number
  placeholder?: { type: string; idx?: number }
}

export interface SyntheticSlideSpec {
  backgroundHex?: string
  hidden?: boolean
  notes?: string
  shapes: SyntheticShapeSpec[]
  chart?: {
    id: string
    name: string
    left: number
    top: number
    width: number
    height: number
    chartXml: string
  }
}

export interface SyntheticDeckSpec {
  slideWidthPt?: number
  slideHeightPt?: number
  theme?: {
    name?: string
    majorFont?: string
    minorFont?: string
    colors?: Partial<Record<string, string>>
  }
  slides: SyntheticSlideSpec[]
}

function escXml(s: string): string {
  return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
}

function ptToEmu(pt: number): number {
  return Math.round(pt * EMU_PER_PT)
}

/**
 * Generate a complete, LibreOffice- and PowerPoint-openable ECMA-376 `.pptx` archive in memory.
 */
export async function buildSyntheticPptx(spec: SyntheticDeckSpec): Promise<Buffer> {
  const zip = new JSZip()
  const wPt = spec.slideWidthPt ?? 960
  const hPt = spec.slideHeightPt ?? 540
  const themeColors = {
    ...DEFAULT_THEME.colors,
    ...(spec.theme?.colors ?? {}),
  }
  const majorFont = spec.theme?.majorFont ?? 'Liberation Sans'
  const minorFont = spec.theme?.minorFont ?? 'Liberation Sans'
  const themeName = spec.theme?.name ?? 'V2 Clean Theme'

  const hexVal = (key: string) => (normalizeHex(themeColors[key] ?? '#000000') ?? '#000000').slice(1)

  const contentTypeOverrides: string[] = [
    '<Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>',
    '<Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>',
    '<Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>',
    '<Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>',
  ]

  zip.file(
    '_rels/.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${NS_RELS}">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
</Relationships>`,
  )

  const themeXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="${NS_A}" name="${escXml(themeName)}">
  <a:themeElements>
    <a:clrScheme name="${escXml(themeName)}">
      <a:dk1><a:srgbClr val="${hexVal('dk1')}"/></a:dk1>
      <a:lt1><a:srgbClr val="${hexVal('lt1')}"/></a:lt1>
      <a:dk2><a:srgbClr val="${hexVal('dk2')}"/></a:dk2>
      <a:lt2><a:srgbClr val="${hexVal('lt2')}"/></a:lt2>
      <a:accent1><a:srgbClr val="${hexVal('accent1')}"/></a:accent1>
      <a:accent2><a:srgbClr val="${hexVal('accent2')}"/></a:accent2>
      <a:accent3><a:srgbClr val="${hexVal('accent3')}"/></a:accent3>
      <a:accent4><a:srgbClr val="${hexVal('accent4')}"/></a:accent4>
      <a:accent5><a:srgbClr val="${hexVal('accent5')}"/></a:accent5>
      <a:accent6><a:srgbClr val="${hexVal('accent6')}"/></a:accent6>
      <a:hlink><a:srgbClr val="${hexVal('hlink')}"/></a:hlink>
      <a:folHlink><a:srgbClr val="${hexVal('folHlink')}"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="${escXml(themeName)}">
      <a:majorFont><a:latin typeface="${escXml(majorFont)}"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>
      <a:minorFont><a:latin typeface="${escXml(minorFont)}"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="Office">
      <a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>
      <a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="28575"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>
      <a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
      <a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
</a:theme>`
  zip.file('ppt/theme/theme1.xml', themeXml)

  zip.file(
    'ppt/slideMasters/slideMaster1.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:p="${NS_P}" xmlns:a="${NS_A}" xmlns:r="${NS_R}">
  <p:cSld>
    <p:bg><p:bgPr><a:solidFill><a:schemeClr val="bg1"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>
    <p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree>
  </p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>
</p:sldMaster>`,
  )
  zip.file(
    'ppt/slideMasters/_rels/slideMaster1.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${NS_RELS}">
  <Relationship Id="rId1" Type="${REL_TYPE_LAYOUT}" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="${REL_TYPE_THEME}" Target="../theme/theme1.xml"/>
</Relationships>`,
  )

  zip.file(
    'ppt/slideLayouts/slideLayout1.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:p="${NS_P}" xmlns:a="${NS_A}" xmlns:r="${NS_R}" type="blank">
  <p:cSld name="Blank">
    <p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/></p:spTree>
  </p:cSld>
</p:sldLayout>`,
  )
  zip.file(
    'ppt/slideLayouts/_rels/slideLayout1.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${NS_RELS}">
  <Relationship Id="rId1" Type="${REL_TYPE_MASTER}" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>`,
  )

  const presRels: string[] = [
    `<Relationship Id="rId1" Type="${REL_TYPE_MASTER}" Target="slideMasters/slideMaster1.xml"/>`,
    `<Relationship Id="rId2" Type="${REL_TYPE_THEME}" Target="theme/theme1.xml"/>`,
  ]
  const sldIds: string[] = []
  let chartCounter = 0

  for (let i = 0; i < spec.slides.length; i++) {
    const s = spec.slides[i]!
    const n = i + 1
    const rId = `rId${n + 2}`
    presRels.push(
      `<Relationship Id="${rId}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide" Target="slides/slide${n}.xml"/>`,
    )
    sldIds.push(`<p:sldId id="${256 + i}" r:id="${rId}"/>`)
    contentTypeOverrides.push(
      `<Override PartName="/ppt/slides/slide${n}.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slide+xml"/>`,
    )

    const slideRelEntries: string[] = [
      `<Relationship Id="rId1" Type="${REL_TYPE_LAYOUT}" Target="../slideLayouts/slideLayout1.xml"/>`,
    ]

    const bgXml = s.backgroundHex
      ? `<p:bg><p:bgPr><a:solidFill><a:srgbClr val="${(normalizeHex(s.backgroundHex) ?? '#FFFFFF').slice(1)}"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>`
      : ''

    const spXmls = s.shapes.map((sh) => {
      const rotAttr = sh.rotationDeg ? ` rot="${Math.round(sh.rotationDeg * 60_000)}"` : ''
      const phXml = sh.placeholder
        ? `<p:ph type="${escXml(sh.placeholder.type)}"${sh.placeholder.idx !== undefined ? ` idx="${sh.placeholder.idx}"` : ''}/>`
        : ''
      const fillXml = sh.noFill
        ? '<a:noFill/>'
        : sh.fillHex
          ? `<a:solidFill><a:srgbClr val="${(normalizeHex(sh.fillHex) ?? '#FFFFFF').slice(1)}"/></a:solidFill>`
          : '<a:noFill/>'

      const txXml =
        sh.text !== undefined
          ? `<p:txBody><a:bodyPr wrap="square" lIns="91440" tIns="45720" rIns="91440" bIns="45720"/><a:lstStyle/>${sh.text
              .split('\n')
              .map((line) => {
                const sz = Math.round((sh.fontSizePt ?? 16) * 100)
                const b = sh.bold ? ' b="1"' : ''
                const clr = sh.fontColorHex
                  ? `<a:solidFill><a:srgbClr val="${(normalizeHex(sh.fontColorHex) ?? '#000000').slice(1)}"/></a:solidFill>`
                  : `<a:solidFill><a:schemeClr val="tx1"/></a:solidFill>`
                const font = `<a:latin typeface="${escXml(sh.fontFamily ?? minorFont)}"/>`
                return `<a:p><a:r><a:rPr lang="en-US" sz="${sz}"${b}>${clr}${font}</a:rPr><a:t>${escXml(line)}</a:t></a:r></a:p>`
              })
              .join('')}</p:txBody>`
          : ''

      return `<p:sp>
        <p:nvSpPr><p:cNvPr id="${escXml(sh.id)}" name="${escXml(sh.name)}"/><p:cNvSpPr${sh.text !== undefined && !sh.fillHex ? ' txBox="1"' : ''}/><p:nvPr>${phXml}</p:nvPr></p:nvSpPr>
        <p:spPr>
          <a:xfrm${rotAttr}><a:off x="${ptToEmu(sh.left)}" y="${ptToEmu(sh.top)}"/><a:ext cx="${ptToEmu(sh.width)}" cy="${ptToEmu(sh.height)}"/></a:xfrm>
          <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
          ${fillXml}
        </p:spPr>
        ${txXml}
      </p:sp>`
    })

    let chartFrameXml = ''
    if (s.chart) {
      chartCounter++
      const cRelId = `rIdChart${chartCounter}`
      const cPath = `ppt/charts/chart${chartCounter}.xml`
      zip.file(cPath, s.chart.chartXml)
      slideRelEntries.push(
        `<Relationship Id="${cRelId}" Type="${REL_TYPE_CHART}" Target="../charts/chart${chartCounter}.xml"/>`,
      )
      contentTypeOverrides.push(
        `<Override PartName="/${cPath}" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`,
      )
      chartFrameXml = `<p:graphicFrame>
        <p:nvGraphicFramePr><p:cNvPr id="${escXml(s.chart.id)}" name="${escXml(s.chart.name)}"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>
        <p:xfrm><a:off x="${ptToEmu(s.chart.left)}" y="${ptToEmu(s.chart.top)}"/><a:ext cx="${ptToEmu(s.chart.width)}" cy="${ptToEmu(s.chart.height)}"/></p:xfrm>
        <a:graphic><a:graphicData uri="${NS_C}"><c:chart xmlns:c="${NS_C}" xmlns:r="${NS_R}" r:id="${cRelId}"/></a:graphicData></a:graphic>
      </p:graphicFrame>`
    }

    if (s.notes) {
      const notesPath = `ppt/notesSlides/notesSlide${n}.xml`
      slideRelEntries.push(
        `<Relationship Id="rIdNotes" Type="${REL_TYPE_NOTES}" Target="../notesSlides/notesSlide${n}.xml"/>`,
      )
      contentTypeOverrides.push(
        `<Override PartName="/${notesPath}" ContentType="application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"/>`,
      )
      zip.file(
        notesPath,
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:notes xmlns:p="${NS_P}" xmlns:a="${NS_A}" xmlns:r="${NS_R}">
  <p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr/>
    <p:sp><p:nvSpPr><p:cNvPr id="2" name="Notes"/><p:cNvSpPr/><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/>
      <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US"/><a:t>${escXml(s.notes)}</a:t></a:r></a:p></p:txBody>
    </p:sp>
  </p:spTree></p:cSld>
</p:notes>`,
      )
    }

    zip.file(
      `ppt/slides/slide${n}.xml`,
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:p="${NS_P}" xmlns:a="${NS_A}" xmlns:r="${NS_R}"${s.hidden ? ' show="0"' : ''}>
  <p:cSld>${bgXml}
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr/>
      ${spXmls.join('\n')}
      ${chartFrameXml}
    </p:spTree>
  </p:cSld>
</p:sld>`,
    )
    zip.file(
      `ppt/slides/_rels/slide${n}.xml.rels`,
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${NS_RELS}">${slideRelEntries.join('')}</Relationships>`,
    )
  }

  zip.file(
    'ppt/presentation.xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:p="${NS_P}" xmlns:a="${NS_A}" xmlns:r="${NS_R}">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
  <p:sldIdLst>${sldIds.join('')}</p:sldIdLst>
  <p:sldSz cx="${ptToEmu(wPt)}" cy="${ptToEmu(hPt)}"/>
  <p:notesSz cx="${ptToEmu(540)}" cy="${ptToEmu(720)}"/>
</p:presentation>`,
  )
  zip.file(
    'ppt/_rels/presentation.xml.rels',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="${NS_RELS}">${presRels.join('')}</Relationships>`,
  )
  zip.file(
    '[Content_Types].xml',
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  ${contentTypeOverrides.join('')}
</Types>`,
  )

  return zip.generateAsync({ type: 'nodebuffer' })
}
