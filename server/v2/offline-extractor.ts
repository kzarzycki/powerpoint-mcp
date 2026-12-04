import { createHash } from 'node:crypto'
import { readFileSync, statSync } from 'node:fs'
import { DOMParser, type Document, type Element } from '@xmldom/xmldom'
import JSZip from 'jszip'
import { extractLayoutsFromZip } from '../xml-helpers.ts'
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

const REL_TYPE_SLIDE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide'
const REL_TYPE_LAYOUT = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout'
const REL_TYPE_MASTER = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster'
const REL_TYPE_THEME = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme'
const REL_TYPE_NOTES = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide'
const REL_TYPE_CHART = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart'

const EMU_PER_PT = 12_700
const MAX_ZIP_ENTRIES = 2_000
const MAX_ZIP_UNCOMPRESSED_BYTES = 100 * 1024 * 1024 // 100 MiB

const SUPPORTED_CHART_TYPES = new Set([
  'barChart',
  'bar3DChart',
  'lineChart',
  'line3DChart',
  'pieChart',
  'pie3DChart',
  'doughnutChart',
  'areaChart',
  'area3DChart',
  'scatterChart',
])

export function parseOoxmlBool(val: string | null | undefined): boolean | undefined {
  if (val === null || val === undefined || val === '') return undefined
  const lower = val.trim().toLowerCase()
  if (lower === '1' || lower === 'true') return true
  if (lower === '0' || lower === 'false') return false
  return undefined
}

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
  targetMode?: string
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
    const targetMode = el.getAttribute('TargetMode') ?? undefined
    if (id && target) {
      out.push({
        id,
        type,
        target: targetMode === 'External' ? target : normalizeTargetPath(partPath, target),
        ...(targetMode ? { targetMode } : {}),
      })
    }
  }
  return out
}

function normalizeZipEntryName(name: string): string {
  const cleaned = name.replace(/\\/g, '/')
  if (cleaned.startsWith('/') || /^[A-Za-z]:/.test(cleaned)) {
    throw new Error(`Invalid absolute ZIP entry path: "${name}"`)
  }
  const parts = cleaned.split('/')
  for (const part of parts) {
    if (part === '..') {
      throw new Error(`Invalid path traversal in ZIP entry: "${name}"`)
    }
  }
  return parts.filter((p) => p !== '' && p !== '.').join('/')
}

async function streamCountBytesWithLimit(entry: JSZip.JSZipObject, remainingBytes: number): Promise<number> {
  return new Promise<number>((resolve, reject) => {
    const stream = entry.nodeStream('nodebuffer')
    let bytes = 0
    let settled = false
    const fail = (err: Error) => {
      if (settled) return
      settled = true
      ;(stream as NodeJS.ReadableStream & { destroy?: () => void }).destroy?.()
      reject(err)
    }
    stream.on('data', (chunk: Buffer) => {
      bytes += chunk.byteLength
      if (bytes > remainingBytes) {
        fail(new Error(`PPTX exceeds maximum uncompressed size (> ${MAX_ZIP_UNCOMPRESSED_BYTES} bytes)`))
      }
    })
    stream.on('error', (err: Error) => fail(err))
    stream.on('end', () => {
      if (!settled) {
        settled = true
        resolve(bytes)
      }
    })
  })
}

export async function validateZipLimits(zip: JSZip): Promise<void> {
  const entries = Object.values(zip.files).filter((f) => !f.dir)
  if (entries.length > MAX_ZIP_ENTRIES) {
    throw new Error(`PPTX exceeds maximum entry count (${entries.length} > ${MAX_ZIP_ENTRIES})`)
  }
  const seenNormalized = new Set<string>()
  let totalBytes = 0
  for (const entry of entries) {
    const normalized = normalizeZipEntryName(entry.name)
    if (seenNormalized.has(normalized)) {
      throw new Error(`PPTX contains duplicate normalized ZIP entry path: "${normalized}"`)
    }
    seenNormalized.add(normalized)
    const remaining = MAX_ZIP_UNCOMPRESSED_BYTES - totalBytes
    const entryBytes = await streamCountBytesWithLimit(entry, remaining)
    totalBytes += entryBytes
  }
}

function parseColorMapElement(el: Element | undefined, baseMap: Record<string, string>): Record<string, string> {
  const map = { ...baseMap }
  if (!el) return map
  for (const key of Object.keys(DEFAULT_COLOR_MAP)) {
    const val = el.getAttribute(key)
    if (val) map[key] = val
  }
  return map
}

function parseColorMap(masterDoc: Document): Record<string, string> {
  const clrMap = masterDoc.getElementsByTagNameNS(NS_P, 'clrMap')[0]
  return parseColorMapElement(clrMap, DEFAULT_COLOR_MAP)
}

function applyColorMapOverride(
  doc: Document | null,
  baseMap: Record<string, string>,
  masterMap: Record<string, string>,
): Record<string, string> {
  if (!doc) return baseMap
  const ovr = doc.getElementsByTagNameNS(NS_P, 'clrMapOvr')[0]
  if (!ovr) return baseMap
  if (ovr.getElementsByTagNameNS(NS_A, 'masterClrMapping').length > 0) {
    return { ...masterMap }
  }
  const overrideMapping = ovr.getElementsByTagNameNS(NS_A, 'overrideClrMapping')[0]
  if (!overrideMapping) return baseMap
  return parseColorMapElement(overrideMapping, baseMap)
}

interface ParsedThemeBundle {
  theme: ResolvedTheme
  fillStyleElements: Element[]
  bgFillStyleElements: Element[]
}

function getDirectElementChildren(parent: Element | undefined): Element[] {
  if (!parent) return []
  const out: Element[] = []
  for (let i = 0; i < parent.childNodes.length; i++) {
    const child = parent.childNodes[i] as Element
    if (child.nodeType === 1) out.push(child)
  }
  return out
}

function parseThemeXml(
  themeXml: string,
  masterIndex: number,
  colorMap: Record<string, string>,
  parser: DOMParser,
): ParsedThemeBundle {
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

  const fmtScheme = doc.getElementsByTagNameNS(NS_A, 'fmtScheme')[0]
  const fillStyleLst = fmtScheme?.getElementsByTagNameNS(NS_A, 'fillStyleLst')[0]
  const bgFillStyleLst = fmtScheme?.getElementsByTagNameNS(NS_A, 'bgFillStyleLst')[0]

  return {
    theme: {
      name: clrScheme?.getAttribute('name') ?? 'Office Theme',
      masterIndex,
      colors,
      colorMap,
      fonts: {
        major: majorLatin?.getAttribute('typeface') || DEFAULT_THEME.fonts.major,
        minor: minorLatin?.getAttribute('typeface') || DEFAULT_THEME.fonts.minor,
      },
    },
    fillStyleElements: getDirectElementChildren(fillStyleLst),
    bgFillStyleElements: getDirectElementChildren(bgFillStyleLst),
  }
}

function parseFillElement(
  container: Element | undefined,
  theme: ResolvedTheme,
  placeholderColorHex?: string,
): ResolvedFill {
  if (!container) return { kind: 'inherited' }

  const children =
    container.localName === 'noFill' ||
    container.localName === 'solidFill' ||
    container.localName === 'gradFill' ||
    container.localName === 'blipFill' ||
    container.localName === 'pattFill'
      ? [container]
      : getDirectElementChildren(container)

  for (const child of children) {
    if (child.localName === 'noFill') return { kind: 'none' }
    if (child.localName === 'solidFill') {
      return { kind: 'solid', color: resolveColorElement(child, theme, placeholderColorHex) }
    }
    if (child.localName === 'gradFill') {
      const firstStop = child.getElementsByTagNameNS(NS_A, 'gs')[0]
      return {
        kind: 'gradient',
        ...(firstStop ? { resolvedColor: resolveColorElement(firstStop, theme, placeholderColorHex) } : {}),
      }
    }
    if (child.localName === 'blipFill') return { kind: 'picture' }
    if (child.localName === 'pattFill') {
      const fgClr = child.getElementsByTagNameNS(NS_A, 'fgClr')[0]
      return {
        kind: 'pattern',
        ...(fgClr ? { resolvedColor: resolveColorElement(fgClr, theme, placeholderColorHex) } : {}),
      }
    }
  }
  return { kind: 'inherited' }
}

function parseBackground(doc: Document | null, theme: ResolvedTheme, themeBundle?: ParsedThemeBundle): ResolvedFill {
  if (!doc) return { kind: 'inherited' }
  const bg = doc.getElementsByTagNameNS(NS_P, 'bg')[0]
  if (!bg) return { kind: 'inherited' }
  const bgPr = bg.getElementsByTagNameNS(NS_P, 'bgPr')[0]
  if (bgPr) return parseFillElement(bgPr, theme)
  const bgRef = bg.getElementsByTagNameNS(NS_P, 'bgRef')[0]
  if (bgRef) {
    const idx = Number.parseInt(bgRef.getAttribute('idx') ?? '0', 10)
    const refColor = resolveColorElement(bgRef, theme)
    const phHex = refColor.status === 'resolved' ? refColor.hex : undefined
    let styleEl: Element | undefined
    if (idx >= 1001 && themeBundle) {
      styleEl = themeBundle.bgFillStyleElements[idx - 1001]
    } else if (idx >= 1 && idx <= 999 && themeBundle) {
      styleEl = themeBundle.fillStyleElements[idx - 1]
    }
    if (styleEl) {
      return parseFillElement(styleEl, theme, phHex)
    }
    return { kind: 'unknown', reason: `Unresolved bgRef idx="${idx}"` }
  }
  return { kind: 'inherited' }
}

function resolveFontTypeface(raw: string | null | undefined, theme: ResolvedTheme): string | undefined {
  if (!raw) return undefined
  if (raw === '+mj-lt' || raw === '+mj-ea' || raw === '+mj-cs') return theme.fonts.major
  if (raw === '+mn-lt' || raw === '+mn-ea' || raw === '+mn-cs') return theme.fonts.minor
  return raw
}

interface TextStyleProps {
  fontSizePt?: number
  fontFamily?: string
  bold?: boolean
  italic?: boolean
  color?: ResolvedColor
}

function extractRunStyleProps(rPr: Element | undefined, theme: ResolvedTheme): TextStyleProps {
  if (!rPr) return {}
  const out: TextStyleProps = {}
  const szAttr = rPr.getAttribute('sz')
  if (szAttr) {
    const sz = Number.parseInt(szAttr, 10)
    if (Number.isFinite(sz) && sz > 0) out.fontSizePt = sz / 100
  }
  const latin = rPr.getElementsByTagNameNS(NS_A, 'latin')[0]?.getAttribute('typeface')
  const fontFamily = resolveFontTypeface(latin, theme)
  if (fontFamily) out.fontFamily = fontFamily
  const b = parseOoxmlBool(rPr.getAttribute('b'))
  if (b !== undefined) out.bold = b
  const it = parseOoxmlBool(rPr.getAttribute('i'))
  if (it !== undefined) out.italic = it
  const solidFill = rPr.getElementsByTagNameNS(NS_A, 'solidFill')[0]
  if (solidFill) out.color = resolveColorElement(solidFill, theme)
  return out
}

function extractLevelStyleFromContainer(
  container: Element | undefined,
  level: number,
  theme: ResolvedTheme,
): TextStyleProps {
  if (!container) return {}
  const clamped = Math.max(0, Math.min(8, level))
  const lvlTag = `lvl${clamped + 1}pPr`
  const lvlEl = container.getElementsByTagNameNS(NS_A, lvlTag)[0]
  const defPPr = container.getElementsByTagNameNS(NS_A, 'defPPr')[0]
  const defProps = extractRunStyleProps(defPPr?.getElementsByTagNameNS(NS_A, 'defRPr')[0], theme)
  const lvlProps = extractRunStyleProps(lvlEl?.getElementsByTagNameNS(NS_A, 'defRPr')[0], theme)
  return mergeTextStyles(defProps, lvlProps)
}

function mergeTextStyles(...layers: Array<TextStyleProps | undefined>): TextStyleProps {
  const out: TextStyleProps = {}
  for (const layer of layers) {
    if (!layer) continue
    if (layer.fontSizePt !== undefined) out.fontSizePt = layer.fontSizePt
    if (layer.fontFamily !== undefined) out.fontFamily = layer.fontFamily
    if (layer.bold !== undefined) out.bold = layer.bold
    if (layer.italic !== undefined) out.italic = layer.italic
    if (layer.color !== undefined) out.color = layer.color
  }
  return out
}

// 2D affine matrix: [a, b, c, d, tx, ty] mapping (x, y) -> (a*x + c*y + tx, b*x + d*y + ty)
type Mat2D = [number, number, number, number, number, number]

const IDENTITY_MAT: Mat2D = [1, 0, 0, 1, 0, 0]

function matMul(m1: Mat2D, m2: Mat2D): Mat2D {
  return [
    m1[0] * m2[0] + m1[2] * m2[1],
    m1[1] * m2[0] + m1[3] * m2[1],
    m1[0] * m2[2] + m1[2] * m2[3],
    m1[1] * m2[2] + m1[3] * m2[3],
    m1[0] * m2[4] + m1[2] * m2[5] + m1[4],
    m1[1] * m2[4] + m1[3] * m2[5] + m1[5],
  ]
}

function applyPoint(m: Mat2D, x: number, y: number): [number, number] {
  return [m[0] * x + m[2] * y + m[4], m[1] * x + m[3] * y + m[5]]
}

function buildGroupTransform(grpSpPr: Element | undefined): { mat: Mat2D; rotDeg: number } {
  const xfrm = grpSpPr?.getElementsByTagNameNS(NS_A, 'xfrm')[0]
  if (!xfrm) return { mat: IDENTITY_MAT, rotDeg: 0 }
  const off = xfrm.getElementsByTagNameNS(NS_A, 'off')[0]
  const ext = xfrm.getElementsByTagNameNS(NS_A, 'ext')[0]
  const chOff = xfrm.getElementsByTagNameNS(NS_A, 'chOff')[0]
  const chExt = xfrm.getElementsByTagNameNS(NS_A, 'chExt')[0]
  if (!off || !ext || !chOff || !chExt) return { mat: IDENTITY_MAT, rotDeg: 0 }

  const ox = emuToPt(Number(off.getAttribute('x') ?? 0))
  const oy = emuToPt(Number(off.getAttribute('y') ?? 0))
  const ow = emuToPt(Number(ext.getAttribute('cx') ?? 0))
  const oh = emuToPt(Number(ext.getAttribute('cy') ?? 0))
  const cx = emuToPt(Number(chOff.getAttribute('x') ?? 0))
  const cy = emuToPt(Number(chOff.getAttribute('y') ?? 0))
  const cw = emuToPt(Number(chExt.getAttribute('cx') ?? 0))
  const ch = emuToPt(Number(chExt.getAttribute('cy') ?? 0))

  const sx = cw > 0 ? ow / cw : 1
  const sy = ch > 0 ? oh / ch : 1
  const flipH = parseOoxmlBool(xfrm.getAttribute('flipH')) === true ? -1 : 1
  const flipV = parseOoxmlBool(xfrm.getAttribute('flipV')) === true ? -1 : 1
  const rotAttr = xfrm.getAttribute('rot')
  const rotDeg = rotAttr ? Number.parseInt(rotAttr, 10) / 60_000 : 0
  const rad = (rotDeg * Math.PI) / 180
  const cos = Math.cos(rad)
  const sin = Math.sin(rad)

  // Map child space (chOff..chOff+chExt) -> centered local -> flip -> rotate -> group center (off + ext/2)
  const tToOrigin: Mat2D = [1, 0, 0, 1, -(cx + cw / 2), -(cy + ch / 2)]
  const tScaleFlip: Mat2D = [sx * flipH, 0, 0, sy * flipV, 0, 0]
  const tRot: Mat2D = [cos, sin, -sin, cos, 0, 0]
  const tToGroup: Mat2D = [1, 0, 0, 1, ox + ow / 2, oy + oh / 2]

  const mat = matMul(tToGroup, matMul(tRot, matMul(tScaleFlip, tToOrigin)))
  return { mat, rotDeg }
}

function transformChildBounds(
  raw: Bounds,
  childRotDeg: number,
  groupMat: Mat2D,
  groupRotDeg: number,
): { bounds: Bounds; rotationDeg: number } {
  if (
    groupMat[0] === 1 &&
    groupMat[1] === 0 &&
    groupMat[2] === 0 &&
    groupMat[3] === 1 &&
    groupMat[4] === 0 &&
    groupMat[5] === 0
  ) {
    return { bounds: raw, rotationDeg: Math.round(childRotDeg * 100) / 100 }
  }
  const centerX = raw.left + raw.width / 2
  const centerY = raw.top + raw.height / 2
  const [tcx, tcy] = applyPoint(groupMat, centerX, centerY)
  // Scale factors along child X and Y axes from the linear part of groupMat
  const scaleX = Math.hypot(groupMat[0], groupMat[1])
  const scaleY = Math.hypot(groupMat[2], groupMat[3])
  const w = Math.max(0, Math.round(raw.width * scaleX * 100) / 100)
  const h = Math.max(0, Math.round(raw.height * scaleY * 100) / 100)
  const totalRot = (((childRotDeg + groupRotDeg) % 360) + 360) % 360
  return {
    bounds: {
      left: Math.round((tcx - w / 2) * 100) / 100,
      top: Math.round((tcy - h / 2) * 100) / 100,
      width: w,
      height: h,
    },
    rotationDeg: Math.round(totalRot * 100) / 100,
  }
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
  if (cx < 0 || cy < 0) return { rotationDeg }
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

interface TextInheritanceContext {
  presDefaultTextStyle?: Element
  masterStyleEl?: Element
  masterPhLstStyle?: Element
  layoutLstStyle?: Element
  shapeLstStyle?: Element
}

function parseTextBody(
  txBody: Element | undefined,
  theme: ResolvedTheme,
  inheritance: TextInheritanceContext,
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

  const shapeLstStyle = txBody.getElementsByTagNameNS(NS_A, 'lstStyle')[0] ?? inheritance.shapeLstStyle
  const pElems = txBody.getElementsByTagNameNS(NS_A, 'p')
  const paragraphs: ParagraphModel[] = []
  const paraTexts: string[] = []

  for (let i = 0; i < pElems.length; i++) {
    const p = pElems[i]!
    const pPr = p.getElementsByTagNameNS(NS_A, 'pPr')[0]
    const level = pPr?.getAttribute('lvl') ? Number.parseInt(pPr.getAttribute('lvl')!, 10) : 0
    const alignment = pPr?.getAttribute('algn') ?? undefined
    const defRPr = pPr?.getElementsByTagNameNS(NS_A, 'defRPr')[0]

    // Full OOXML inheritance chain (least specific -> most specific):
    // presentation defaultTextStyle -> master txStyles -> master ph lstStyle -> layout ph lstStyle -> shape lstStyle -> pPr/defRPr
    const inheritedForLevel = mergeTextStyles(
      extractLevelStyleFromContainer(inheritance.presDefaultTextStyle, level, theme),
      extractLevelStyleFromContainer(inheritance.masterStyleEl, level, theme),
      extractLevelStyleFromContainer(inheritance.masterPhLstStyle, level, theme),
      extractLevelStyleFromContainer(inheritance.layoutLstStyle, level, theme),
      extractLevelStyleFromContainer(shapeLstStyle, level, theme),
      extractRunStyleProps(defRPr, theme),
    )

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
      const effective = mergeTextStyles(inheritedForLevel, extractRunStyleProps(rPr, theme))
      const color: ResolvedColor = effective.color ?? {
        status: 'unresolved',
        reason: 'Text color not specified in run or inheritance chain',
      }

      runs.push({
        text: runText,
        ...(effective.fontFamily ? { fontFamily: effective.fontFamily } : {}),
        ...(effective.fontSizePt !== undefined ? { fontSizePt: effective.fontSizePt } : {}),
        ...(effective.bold !== undefined ? { bold: effective.bold } : {}),
        ...(effective.italic !== undefined ? { italic: effective.italic } : {}),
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

function parseIndexedNumCache(container: Element | undefined): {
  values: Array<number | null>
  declaredPointCount?: number
  hasSparseHoles: boolean
} {
  if (!container) return { values: [], hasSparseHoles: false }
  const ptCountEl = container.getElementsByTagNameNS(NS_C, 'ptCount')[0]
  const declared = ptCountEl?.getAttribute('val') ? Number.parseInt(ptCountEl.getAttribute('val')!, 10) : undefined
  const pts = container.getElementsByTagNameNS(NS_C, 'pt')
  const byIdx = new Map<number, number | null>()
  let maxIdx = -1
  for (let j = 0; j < pts.length; j++) {
    const pt = pts[j]!
    const idxAttr = pt.getAttribute('idx')
    const idx = idxAttr !== null ? Number.parseInt(idxAttr, 10) : j
    if (!Number.isFinite(idx) || idx < 0) continue
    maxIdx = Math.max(maxIdx, idx)
    const raw = pt.getElementsByTagNameNS(NS_C, 'v')[0]?.textContent?.trim() ?? ''
    if (raw === '') {
      byIdx.set(idx, null)
    } else {
      const num = Number(raw)
      byIdx.set(idx, Number.isFinite(num) ? num : null)
    }
  }
  const len = Math.max(declared ?? 0, maxIdx + 1)
  const values: Array<number | null> = []
  let hasSparseHoles = false
  for (let idx = 0; idx < len; idx++) {
    if (!byIdx.has(idx)) {
      hasSparseHoles = true
      values.push(null)
    } else {
      values.push(byIdx.get(idx) ?? null)
    }
  }
  return { values, ...(declared !== undefined ? { declaredPointCount: declared } : {}), hasSparseHoles }
}

function parseIndexedStrCache(container: Element | undefined): Array<string | null> {
  if (!container) return []
  const ptCountEl = container.getElementsByTagNameNS(NS_C, 'ptCount')[0]
  const declared = ptCountEl?.getAttribute('val') ? Number.parseInt(ptCountEl.getAttribute('val')!, 10) : undefined
  const pts = container.getElementsByTagNameNS(NS_C, 'pt')
  const byIdx = new Map<number, string | null>()
  let maxIdx = -1
  for (let j = 0; j < pts.length; j++) {
    const pt = pts[j]!
    const idxAttr = pt.getAttribute('idx')
    const idx = idxAttr !== null ? Number.parseInt(idxAttr, 10) : j
    if (!Number.isFinite(idx) || idx < 0) continue
    maxIdx = Math.max(maxIdx, idx)
    const raw = pt.getElementsByTagNameNS(NS_C, 'v')[0]?.textContent ?? null
    byIdx.set(idx, raw)
  }
  const len = Math.max(declared ?? 0, maxIdx + 1)
  const out: Array<string | null> = []
  for (let idx = 0; idx < len; idx++) {
    out.push(byIdx.get(idx) ?? null)
  }
  return out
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

    const supported = SUPPORTED_CHART_TYPES.has(chartType)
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

      if (chartType === 'scatterChart') {
        const xVal = parseIndexedNumCache(ser.getElementsByTagNameNS(NS_C, 'xVal')[0])
        const yVal = parseIndexedNumCache(ser.getElementsByTagNameNS(NS_C, 'yVal')[0])
        series.push({
          name: serName,
          values: yVal.values,
          xValues: xVal.values,
          ...(yVal.declaredPointCount !== undefined ? { declaredPointCount: yVal.declaredPointCount } : {}),
          hasSparseHoles: xVal.hasSparseHoles || yVal.hasSparseHoles,
        })
      } else {
        const catEl = ser.getElementsByTagNameNS(NS_C, 'cat')[0]
        const serCats = parseIndexedStrCache(catEl)
        if (i === 0 && serCats.length > 0) {
          categories = serCats.map((c) => c ?? '')
        }
        const val = parseIndexedNumCache(ser.getElementsByTagNameNS(NS_C, 'val')[0])
        series.push({
          name: serName,
          values: val.values,
          ...(serCats.length > 0 ? { categories: serCats } : {}),
          ...(val.declaredPointCount !== undefined ? { declaredPointCount: val.declaredPointCount } : {}),
          hasSparseHoles: val.hasSparseHoles,
        })
      }
    }

    return {
      chartType,
      ...(titleTexts.length > 0 ? { title: titleTexts.join('') } : {}),
      categories,
      series,
      supported,
      ...(!supported ? { unsupportedReason: `Chart type "${chartType}" semantics are not validated` } : {}),
    }
  } catch (err) {
    return {
      chartType: 'unknown',
      categories: [],
      series: [],
      supported: false,
      parseError: err instanceof Error ? err.message : String(err),
    }
  }
}

interface OrderedSlideEntry {
  slidePath: string
  slideId: string
}

async function resolveOrderedSlidesStrict(
  zip: JSZip,
  presDoc: Document,
  presRels: RelEntry[],
  strict: boolean,
): Promise<OrderedSlideEntry[]> {
  const relById = new Map(presRels.map((r) => [r.id, r]))
  const sldIdLst = presDoc.getElementsByTagNameNS(NS_P, 'sldIdLst')[0]
  const out: OrderedSlideEntry[] = []
  if (sldIdLst) {
    const sldIds = sldIdLst.getElementsByTagNameNS(NS_P, 'sldId')
    for (let i = 0; i < sldIds.length; i++) {
      const el = sldIds[i]!
      const idAttr = el.getAttribute('id') ?? String(256 + i)
      const rId = el.getAttributeNS(NS_R, 'id') ?? el.getAttribute('r:id') ?? ''
      const rel = relById.get(rId)
      if (!rel || rel.type !== REL_TYPE_SLIDE) {
        if (strict) throw new Error(`Invalid or missing slide relationship "${rId}" in presentation.xml`)
        continue
      }
      if (!zip.file(rel.target)) {
        if (strict) throw new Error(`Missing slide part "${rel.target}" referenced by presentation.xml`)
        continue
      }
      out.push({ slidePath: rel.target, slideId: `sld-${idAttr}` })
    }
    return out
  }
  return out
}

function resolveOrderedMasterPaths(presDoc: Document, presRels: RelEntry[], zip: JSZip, strict: boolean): string[] {
  const relById = new Map(presRels.map((r) => [r.id, r]))
  const masterIdLst = presDoc.getElementsByTagNameNS(NS_P, 'sldMasterIdLst')[0]
  const ordered: string[] = []
  if (masterIdLst) {
    const masterIds = masterIdLst.getElementsByTagNameNS(NS_P, 'sldMasterId')
    for (let i = 0; i < masterIds.length; i++) {
      const el = masterIds[i]!
      const rId = el.getAttributeNS(NS_R, 'id') ?? el.getAttribute('r:id') ?? ''
      const rel = relById.get(rId)
      if (!rel || rel.type !== REL_TYPE_MASTER) {
        if (strict) {
          throw new Error(
            `Invalid PPTX package: <p:sldMasterId r:id="${rId}"> does not resolve to a slideMaster relationship`,
          )
        }
        continue
      }
      if (!ordered.includes(rel.target)) {
        ordered.push(rel.target)
      }
    }
  }
  if (strict) {
    if (ordered.length === 0) {
      throw new Error('Invalid PPTX package: presentation.xml has no valid <p:sldMasterIdLst> slideMaster entries')
    }
    return ordered
  }
  if (ordered.length === 0) {
    for (const rel of presRels) {
      if (rel.type === REL_TYPE_MASTER && !ordered.includes(rel.target)) {
        ordered.push(rel.target)
      }
    }
  }
  if (ordered.length === 0) {
    const fallback = Object.keys(zip.files)
      .filter((p) => /^ppt\/slideMasters\/slideMaster\d+\.xml$/.test(p))
      .sort()
    ordered.push(...fallback)
  }
  return ordered
}

async function resolveLayoutPartPathsForMaster(
  zip: JSZip,
  masterDoc: Document | null,
  masterPath: string,
  parser: DOMParser,
): Promise<Map<number, string>> {
  const byLayoutIndex = new Map<number, string>()
  if (!masterDoc) return byLayoutIndex
  const mRels = await readRels(zip, masterPath, parser)
  const relById = new Map(mRels.map((r) => [r.id, r]))
  const layoutIdLst = masterDoc.getElementsByTagNameNS(NS_P, 'sldLayoutIdLst')[0]
  if (!layoutIdLst) return byLayoutIndex
  const ids = layoutIdLst.getElementsByTagNameNS(NS_P, 'sldLayoutId')
  for (let i = 0; i < ids.length; i++) {
    const rId = ids[i]!.getAttributeNS(NS_R, 'id') ?? ids[i]!.getAttribute('r:id') ?? ''
    const rel = relById.get(rId)
    if (rel && rel.type === REL_TYPE_LAYOUT) {
      byLayoutIndex.set(i, rel.target)
    }
  }
  return byLayoutIndex
}

interface PlaceholderFallbackEntry {
  bounds?: Bounds
  lstStyle?: Element
}

function collectPlaceholderMap(doc: Document | null): Map<string, PlaceholderFallbackEntry> {
  const map = new Map<string, PlaceholderFallbackEntry>()
  if (!doc) return map
  const sps = doc.getElementsByTagNameNS(NS_P, 'sp')
  for (let i = 0; i < sps.length; i++) {
    const sp = sps[i]!
    const ph = sp.getElementsByTagNameNS(NS_P, 'ph')[0]
    if (!ph) continue
    const phIdx = ph.getAttribute('idx') ?? '0'
    const phType = ph.getAttribute('type') ?? 'obj'
    const spPr = sp.getElementsByTagNameNS(NS_P, 'spPr')[0]
    const { bounds } = parseBounds(spPr)
    const lstStyle = sp.getElementsByTagNameNS(NS_P, 'txBody')[0]?.getElementsByTagNameNS(NS_A, 'lstStyle')[0]
    const entry: PlaceholderFallbackEntry = { ...(bounds ? { bounds } : {}), ...(lstStyle ? { lstStyle } : {}) }
    map.set(`type:${phType}:idx:${phIdx}`, entry)
    if (!map.has(`idx:${phIdx}`)) map.set(`idx:${phIdx}`, entry)
    if (!map.has(`type:${phType}`)) map.set(`type:${phType}`, entry)
  }
  return map
}

function lookupPlaceholder(
  map: Map<string, PlaceholderFallbackEntry>,
  ph: { type: string; idx: number },
): PlaceholderFallbackEntry | undefined {
  return map.get(`type:${ph.type}:idx:${ph.idx}`) ?? map.get(`idx:${ph.idx}`) ?? map.get(`type:${ph.type}`)
}

function selectMasterTextStyle(
  masterDoc: Document | null | undefined,
  placeholderType: string | undefined,
): Element | undefined {
  if (!masterDoc) return undefined
  const txStyles = masterDoc.getElementsByTagNameNS(NS_P, 'txStyles')[0]
  if (!txStyles) return undefined
  if (placeholderType === 'title' || placeholderType === 'ctrTitle') {
    return txStyles.getElementsByTagNameNS(NS_P, 'titleStyle')[0]
  }
  if (placeholderType === 'body' || placeholderType === 'subTitle' || placeholderType === 'obj') {
    return txStyles.getElementsByTagNameNS(NS_P, 'bodyStyle')[0]
  }
  return txStyles.getElementsByTagNameNS(NS_P, 'otherStyle')[0]
}

async function collectTransitiveDependencies(
  zip: JSZip,
  rootPartPaths: string[],
  parser: DOMParser,
): Promise<Array<string | Buffer>> {
  const visited = new Set<string>()
  const queue = [...rootPartPaths.filter(Boolean)]
  const entries: Array<{ path: string; data: Buffer }> = []

  while (queue.length > 0) {
    const partPath = queue.shift()!
    if (visited.has(partPath)) continue
    visited.add(partPath)

    const partFile = zip.file(partPath)
    if (partFile) {
      entries.push({ path: partPath, data: Buffer.from(await partFile.async('uint8array')) })
    }
    const rPath = relsPathFor(partPath)
    const relsFile = zip.file(rPath)
    if (relsFile && !visited.has(rPath)) {
      visited.add(rPath)
      entries.push({ path: rPath, data: Buffer.from(await relsFile.async('uint8array')) })
      const rels = await readRels(zip, partPath, parser)
      for (const rel of rels) {
        if (rel.targetMode === 'External') continue
        if (
          rel.type.includes('/image') ||
          rel.type === REL_TYPE_CHART ||
          rel.type === REL_TYPE_LAYOUT ||
          rel.type === REL_TYPE_MASTER ||
          rel.type === REL_TYPE_THEME ||
          rel.type === REL_TYPE_NOTES ||
          rel.type.includes('/chartColorStyle') ||
          rel.type.includes('/chartStyle') ||
          rel.type.includes('/package')
        ) {
          if (!visited.has(rel.target)) queue.push(rel.target)
        }
      }
    }
  }

  entries.sort((a, b) => a.path.localeCompare(b.path))
  const out: Array<string | Buffer> = []
  for (const e of entries) {
    out.push(e.path, e.data)
  }
  return out
}

export async function extractDeckModelFromZip(
  zip: JSZip,
  options?: { filePath?: string; source?: 'live' | 'file'; strict?: boolean },
): Promise<DeckModel> {
  const strict = options?.strict ?? true
  await validateZipLimits(zip)
  const parser = new DOMParser()

  // 1. Validate & parse ppt/presentation.xml
  const presXml = (await zip.file('ppt/presentation.xml')?.async('string')) ?? ''
  if (!presXml) {
    throw new Error('Invalid PPTX package: missing required part ppt/presentation.xml')
  }
  const presDoc = parser.parseFromString(presXml, 'text/xml')
  const presRoot = presDoc.getElementsByTagNameNS(NS_P, 'presentation')[0]
  if (!presRoot) {
    throw new Error('Invalid PPTX package: ppt/presentation.xml missing <p:presentation> root element')
  }

  let slideWidth = 960
  let slideHeight = 540
  const sldSz = presDoc.getElementsByTagNameNS(NS_P, 'sldSz')[0]
  if (sldSz) {
    const cx = Number.parseInt(sldSz.getAttribute('cx') ?? '0', 10)
    const cy = Number.parseInt(sldSz.getAttribute('cy') ?? '0', 10)
    if (cx > 0) slideWidth = emuToPt(cx)
    if (cy > 0) slideHeight = emuToPt(cy)
  }
  const presDefaultTextStyle = presDoc.getElementsByTagNameNS(NS_P, 'defaultTextStyle')[0]

  // 2. Discover masters & per-master themes in <p:sldMasterIdLst> order (consistent with extractLayoutsFromZip)
  const presRels = await readRels(zip, 'ppt/presentation.xml', parser)
  const masterPaths = resolveOrderedMasterPaths(presDoc, presRels, zip, strict)

  const masterIndexByPath = new Map<string, number>()
  const masterDocs = new Map<string, { doc: Document; xml: string; phMap: Map<string, PlaceholderFallbackEntry> }>()
  const masterThemeBundles = new Map<string, ParsedThemeBundle>()
  const masterThemePaths = new Map<string, string>()
  const masterLayoutPartMaps = new Map<number, Map<number, string>>()
  const themes: ResolvedTheme[] = []

  for (let m = 0; m < masterPaths.length; m++) {
    const mPath = masterPaths[m]!
    masterIndexByPath.set(mPath, m)
    const mXml = (await zip.file(mPath)?.async('string')) ?? ''
    if (!mXml && strict) {
      throw new Error(`Invalid PPTX package: missing slideMaster part "${mPath}"`)
    }
    const mDoc = mXml ? parser.parseFromString(mXml, 'text/xml') : null
    if (mDoc) {
      masterDocs.set(mPath, { doc: mDoc, xml: mXml, phMap: collectPlaceholderMap(mDoc) })
    }
    masterLayoutPartMaps.set(m, await resolveLayoutPartPathsForMaster(zip, mDoc, mPath, parser))
    const colorMap = mDoc ? parseColorMap(mDoc) : { ...DEFAULT_COLOR_MAP }

    const mRels = await readRels(zip, mPath, parser)
    const themeRel = mRels.find((r) => r.type === REL_TYPE_THEME)
    if (strict) {
      if (!themeRel) {
        throw new Error(`Invalid PPTX package: slideMaster "${mPath}" is missing required theme relationship`)
      }
      if (!zip.file(themeRel.target)) {
        throw new Error(`Invalid PPTX package: missing theme part "${themeRel.target}" referenced by "${mPath}"`)
      }
    }
    const fallbackThemePath = strict
      ? undefined
      : Object.keys(zip.files).find((p) => /^ppt\/theme\/theme\d+\.xml$/.test(p))
    const themePath = themeRel?.target ?? fallbackThemePath
    if (themePath) masterThemePaths.set(mPath, themePath)
    const themeXml = themePath ? ((await zip.file(themePath)?.async('string')) ?? '') : ''
    if (themeXml) {
      const bundle = parseThemeXml(themeXml, m, colorMap, parser)
      masterThemeBundles.set(mPath, bundle)
      themes.push(bundle.theme)
    } else {
      const fallbackBundle: ParsedThemeBundle = {
        theme: { ...DEFAULT_THEME, masterIndex: m, colorMap },
        fillStyleElements: [],
        bgFillStyleElements: [],
      }
      masterThemeBundles.set(mPath, fallbackBundle)
      themes.push(fallbackBundle.theme)
    }
  }

  if (themes.length === 0) {
    const fallbackThemePath = Object.keys(zip.files).find((p) => /^ppt\/theme\/theme\d+\.xml$/.test(p))
    const themeXml = fallbackThemePath ? ((await zip.file(fallbackThemePath)?.async('string')) ?? '') : ''
    themes.push(themeXml ? parseThemeXml(themeXml, 0, { ...DEFAULT_COLOR_MAP }, parser).theme : { ...DEFAULT_THEME })
  }
  const primaryTheme = themes[0]!

  // 3. Extract layouts (propagating errors in strict mode — never silently returning empty layouts on broken packages)
  const rawLayouts = await extractLayoutsFromZip(zip)
  const layouts: LayoutModel[] = rawLayouts.map((l) => {
    const partPath = masterLayoutPartMaps.get(l.masterIndex)?.get(l.layoutIndexInMaster)
    return {
      index: l.index,
      masterIndex: l.masterIndex,
      layoutIndexInMaster: l.layoutIndexInMaster,
      ...(partPath ? { partPath } : {}),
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
    }
  })
  const layoutByPartPath = new Map<string, LayoutModel>()
  for (const layout of layouts) {
    if (layout.partPath) layoutByPartPath.set(layout.partPath, layout)
  }

  // 4. Extract slides in presentation order (1-based)
  const orderedSlides = await resolveOrderedSlidesStrict(zip, presDoc, presRels, strict)
  const slides: SlideModel[] = []
  const slideUsageByLayoutKey = new Map<string, number[]>()

  for (let idx = 0; idx < orderedSlides.length; idx++) {
    const entry = orderedSlides[idx]!
    const slideNumber = idx + 1
    const slideXml = (await zip.file(entry.slidePath)?.async('string')) ?? ''
    if (!slideXml) {
      if (strict) throw new Error(`Missing slide XML content at "${entry.slidePath}"`)
      continue
    }
    const slideDoc = parser.parseFromString(slideXml, 'text/xml')
    const sldEl = slideDoc.getElementsByTagNameNS(NS_P, 'sld')[0]
    if (!sldEl && strict) {
      throw new Error(`Invalid slide XML at "${entry.slidePath}": missing <p:sld> root`)
    }
    const showAttr = parseOoxmlBool(sldEl?.getAttribute('show'))
    const hidden = showAttr === false

    // Resolve layout & master for this slide
    const slideRels = await readRels(zip, entry.slidePath, parser)
    const layoutRel = slideRels.find((r) => r.type === REL_TYPE_LAYOUT)
    const layoutPartPath = layoutRel?.target
    if (strict) {
      if (!layoutPartPath) {
        throw new Error(`Invalid PPTX package: slide "${entry.slidePath}" is missing required slideLayout relationship`)
      }
      if (!zip.file(layoutPartPath)) {
        throw new Error(
          `Invalid PPTX package: missing slideLayout part "${layoutPartPath}" referenced by "${entry.slidePath}"`,
        )
      }
    }
    const layoutXml = layoutPartPath ? ((await zip.file(layoutPartPath)?.async('string')) ?? '') : ''
    const layoutDoc = layoutXml ? parser.parseFromString(layoutXml, 'text/xml') : null
    const layoutRoot = layoutDoc?.getElementsByTagNameNS(NS_P, 'sldLayout')[0]
    const layoutType = layoutRoot?.getAttribute('type') ?? undefined
    const layoutName = layoutDoc?.getElementsByTagNameNS(NS_P, 'cSld')[0]?.getAttribute('name') ?? 'Unknown'

    let masterPath = strict ? undefined : masterPaths[0]
    if (layoutPartPath) {
      const lRels = await readRels(zip, layoutPartPath, parser)
      const mRel = lRels.find((r) => r.type === REL_TYPE_MASTER)
      if (strict) {
        if (!mRel) {
          throw new Error(
            `Invalid PPTX package: slideLayout "${layoutPartPath}" is missing required slideMaster relationship`,
          )
        }
        if (!zip.file(mRel.target)) {
          throw new Error(
            `Invalid PPTX package: missing slideMaster part "${mRel.target}" referenced by "${layoutPartPath}"`,
          )
        }
        if (!masterIndexByPath.has(mRel.target)) {
          throw new Error(
            `Invalid PPTX package: slideLayout "${layoutPartPath}" references slideMaster "${mRel.target}" not listed in <p:sldMasterIdLst>`,
          )
        }
      }
      if (mRel) masterPath = mRel.target
    }
    const resolvedMasterIdx = masterPath ? masterIndexByPath.get(masterPath) : undefined
    if (strict && resolvedMasterIdx === undefined) {
      throw new Error(`Invalid PPTX package: slide "${entry.slidePath}" could not resolve a declared slideMaster`)
    }
    const masterIndex = resolvedMasterIdx ?? 0
    const baseTheme = themes[masterIndex] ?? primaryTheme
    const masterThemeBundle = masterPath ? masterThemeBundles.get(masterPath) : undefined
    const masterDocEntry = masterPath ? masterDocs.get(masterPath) : undefined

    // Build effective slide color map: master clrMap -> layout clrMapOvr -> slide clrMapOvr
    const layoutClrMap = applyColorMapOverride(layoutDoc, baseTheme.colorMap, baseTheme.colorMap)
    const effectiveClrMap = applyColorMapOverride(slideDoc, layoutClrMap, baseTheme.colorMap)
    const theme: ResolvedTheme = {
      ...baseTheme,
      colorMap: effectiveClrMap,
    }

    // Record layout usage by unique part path (or fallback masterIndex+name)
    const matchedLayout = layoutPartPath ? layoutByPartPath.get(layoutPartPath) : undefined
    const usageKey = layoutPartPath ?? `${masterIndex}:${layoutName}`
    const usedList = slideUsageByLayoutKey.get(usageKey) ?? []
    usedList.push(slideNumber)
    slideUsageByLayoutKey.set(usageKey, usedList)

    // Background inheritance: slide -> layout -> master -> theme bg1
    let background = parseBackground(slideDoc, theme, masterThemeBundle)
    if (background.kind === 'inherited') background = parseBackground(layoutDoc, theme, masterThemeBundle)
    if (background.kind === 'inherited') {
      background = parseBackground(masterDocEntry?.doc ?? null, theme, masterThemeBundle)
    }
    if (background.kind === 'inherited') {
      const bgHex = theme.colors[theme.colorMap.bg1 ?? 'lt1'] ?? '#FFFFFF'
      background = { kind: 'solid', color: { status: 'resolved', hex: bgHex } }
    }

    // Placeholder fallback maps (layout -> master)
    const layoutPhMap = collectPlaceholderMap(layoutDoc)
    const masterPhMap = masterDocEntry?.phMap ?? new Map<string, PlaceholderFallbackEntry>()

    // Walk spTree children (preserving z-order, composing full affine group transforms)
    const spTree = slideDoc.getElementsByTagNameNS(NS_P, 'spTree')[0]
    const shapes: ShapeModel[] = []
    let zOrder = 0

    const collectShapes = async (
      parent: Element,
      groupId?: string,
      groupMat: Mat2D = IDENTITY_MAT,
      groupRotDeg = 0,
    ): Promise<void> => {
      for (let i = 0; i < parent.childNodes.length; i++) {
        const node = parent.childNodes[i] as Element
        if (node.nodeType !== 1) continue
        const local = node.localName

        if (local === 'grpSp') {
          const grpNv = node.getElementsByTagNameNS(NS_P, 'cNvPr')[0]
          const gId = grpNv?.getAttribute('id') ?? `group-${zOrder}`
          const grpSpPr = node.getElementsByTagNameNS(NS_P, 'grpSpPr')[0]
          const { mat: localMat, rotDeg: localRot } = buildGroupTransform(grpSpPr)
          const composedMat = matMul(groupMat, localMat)
          await collectShapes(node, gId, composedMat, groupRotDeg + localRot)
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
          const { bounds: ownBounds, rotationDeg: ownRot } = parseBounds(spPr)
          const layoutPh = placeholder ? lookupPlaceholder(layoutPhMap, placeholder) : undefined
          const masterPh = placeholder ? lookupPlaceholder(masterPhMap, placeholder) : undefined
          const resolvedRawBounds = ownBounds ?? layoutPh?.bounds ?? masterPh?.bounds
          const boundsResolved = resolvedRawBounds !== undefined
          const rawBounds = resolvedRawBounds ?? { left: 0, top: 0, width: 0, height: 0 }
          const { bounds, rotationDeg } = transformChildBounds(rawBounds, ownRot, groupMat, groupRotDeg)

          const isTxBox = parseOoxmlBool(nv?.getElementsByTagNameNS(NS_P, 'cNvSpPr')[0]?.getAttribute('txBox')) === true
          const shapeType: ShapeModel['type'] =
            local === 'cxnSp' ? 'line' : placeholder ? 'placeholder' : isTxBox ? 'textbox' : 'shape'

          const fill = parseFillElement(spPr, theme)
          const line = parseLine(spPr, theme)
          const txBody = node.getElementsByTagNameNS(NS_P, 'txBody')[0]
          const masterStyleEl = selectMasterTextStyle(masterDocEntry?.doc, placeholder?.type)
          const text = parseTextBody(txBody, theme, {
            presDefaultTextStyle,
            masterStyleEl,
            masterPhLstStyle: masterPh?.lstStyle,
            layoutLstStyle: layoutPh?.lstStyle,
          })

          shapes.push({
            id,
            name,
            type: shapeType,
            ...(placeholder ? { placeholder } : {}),
            bounds,
            boundsResolved,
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
          const { bounds: ownBounds, rotationDeg: ownRot } = parseBounds(spPr)
          const boundsResolved = ownBounds !== undefined
          const rawBounds = ownBounds ?? { left: 0, top: 0, width: 0, height: 0 }
          const { bounds, rotationDeg } = transformChildBounds(rawBounds, ownRot, groupMat, groupRotDeg)
          shapes.push({
            id,
            name,
            type: 'picture',
            bounds,
            boundsResolved,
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
          const boundsResolved = Boolean(off && ext)
          const rawBounds: Bounds = {
            left: off ? emuToPt(Number(off.getAttribute('x') ?? 0)) : 0,
            top: off ? emuToPt(Number(off.getAttribute('y') ?? 0)) : 0,
            width: ext ? Math.max(0, emuToPt(Number(ext.getAttribute('cx') ?? 0))) : 0,
            height: ext ? Math.max(0, emuToPt(Number(ext.getAttribute('cy') ?? 0))) : 0,
          }
          const rotAttr = xfrm?.getAttribute('rot')
          const ownRot = rotAttr ? Number.parseInt(rotAttr, 10) / 60_000 : 0
          const { bounds, rotationDeg } = transformChildBounds(rawBounds, ownRot, groupMat, groupRotDeg)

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
              boundsResolved,
              rotationDeg,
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
              : { chartType: 'unknown', categories: [], series: [], supported: false, parseError: 'Missing chart part' }
            shapes.push({
              id,
              name,
              type: 'chart',
              bounds,
              boundsResolved,
              rotationDeg,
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

    // Transitive composite content hash: presentation.xml (dims + defaultTextStyle) + slide + layout + master + theme + rels + transitive assets
    const depRoots = [
      entry.slidePath,
      ...(layoutPartPath ? [layoutPartPath] : []),
      ...(masterPath ? [masterPath] : []),
      ...(masterPath && masterThemePaths.get(masterPath) ? [masterThemePaths.get(masterPath)!] : []),
    ]
    const transitiveDeps = await collectTransitiveDependencies(zip, depRoots, parser)
    const contentHash = sha256([`dim:${slideWidth}x${slideHeight}`, presXml, ...transitiveDeps])

    slides.push({
      slide: slideNumber,
      id: entry.slideId,
      layout: layoutName,
      ...(layoutType ? { layoutType } : {}),
      ...(layoutPartPath ? { layoutPartPath } : {}),
      ...(matchedLayout ? { layoutIndexInMaster: matchedLayout.layoutIndexInMaster } : {}),
      masterIndex,
      hidden,
      background,
      shapes,
      ...(notes ? { notes } : {}),
      contentHash,
    })
  }

  for (const layout of layouts) {
    const used =
      (layout.partPath ? slideUsageByLayoutKey.get(layout.partPath) : undefined) ??
      slideUsageByLayoutKey.get(`${layout.masterIndex}:${layout.name}`)
    if (used && used.length > 0) layout.usedBySlides = used
  }

  const deckRevision = sha256([`dim:${slideWidth}x${slideHeight}`, presXml, ...slides.map((s) => s.contentHash ?? '')])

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

export async function extractDeckModelFromBuffer(
  buf: Buffer,
  options?: { filePath?: string; source?: 'live' | 'file'; strict?: boolean },
): Promise<DeckModel> {
  if (buf.byteLength > MAX_ZIP_UNCOMPRESSED_BYTES) {
    throw new Error(`PPTX file exceeds maximum allowed size (> ${MAX_ZIP_UNCOMPRESSED_BYTES} bytes)`)
  }
  const zip = await JSZip.loadAsync(buf)
  return extractDeckModelFromZip(zip, options)
}

export async function extractDeckModelFromFile(filePath: string): Promise<DeckModel> {
  const st = statSync(filePath)
  if (st.size > MAX_ZIP_UNCOMPRESSED_BYTES) {
    throw new Error(`PPTX file exceeds maximum allowed size (${st.size} > ${MAX_ZIP_UNCOMPRESSED_BYTES} bytes)`)
  }
  const buf = readFileSync(filePath)
  return extractDeckModelFromBuffer(buf, { filePath, source: 'file', strict: true })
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
  <p:txStyles>
    <p:titleStyle><a:lvl1pPr><a:defRPr sz="3200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mj-lt"/></a:defRPr></a:lvl1pPr></p:titleStyle>
    <p:bodyStyle><a:lvl1pPr><a:defRPr sz="1800"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:lvl1pPr></p:bodyStyle>
    <p:otherStyle><a:defPPr><a:defRPr sz="1800"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/></a:defRPr></a:defPPr></p:otherStyle>
  </p:txStyles>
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
