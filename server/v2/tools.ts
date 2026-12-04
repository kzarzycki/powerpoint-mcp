import { existsSync, readFileSync, statSync } from 'node:fs'
import { resolve } from 'node:path'
import type { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js'
import JSZip from 'jszip'
import { z } from 'zod'
import { CommandOutcomeError } from '../bridge.ts'
import { buildChartRelationship, buildChartXml, buildGraphicFrame, resolveChartPosition } from '../chart-builder.ts'
import { buildSvgUrl, parseIconId, recolorSvg, searchIcons } from '../icons.ts'
import { buildNotesInjection } from '../notes-helpers.ts'
import { buildEditedZipBase64, extractZipFiles, listZipPaths } from '../xml-helpers.ts'
import { type ComposeSlideInput, composeSlide } from './compose.ts'
import { type BridgeClient, diagnoseBridgeStatus } from './daemon.ts'
import type { ShapeModel } from './deck-model.ts'
import {
  captureLiveSlidePngBase64,
  exportLiveOoxmlBuffer,
  loadDeckFromTarget,
  parseSlideSelection,
  queryLiveCanvasDimensions,
  readLiveDeckModel,
} from './live-extractor.ts'
import { extractDeckModelFromFile, validateZipLimits } from './offline-extractor.ts'
import {
  BrandPackSchema,
  DeckPatchOpSchema,
  extractBrandPackFromDeck,
  inspectLocalImage,
  patchPptxDeck,
} from './patcher.ts'
import {
  DEFAULT_VISUAL_RUBRIC,
  effectiveBounds,
  lintDeckModel,
  ModelFamilySchema,
  recommendedReviewerFamilies,
  VerdictStore,
  VISUAL_VERDICT_JSON_SCHEMA,
  VisualVerdictInputSchema,
} from './quality-engine.ts'
import { type QualityProfile, resolveQualityProfile } from './quality-profile.ts'
import { clearRenderCache, type RenderResultItem, renderLiveSlides, renderOfflinePptx } from './renderer.ts'
import {
  type BatchOp,
  BatchOpSchema,
  BatchPlanSchema,
  compileDeckSdkScript,
  getSdkReference,
  MAX_BATCH_COMMANDS,
  MAX_SCRIPT_RESULT_BYTES,
  MAX_SCRIPT_TIMEOUT_MS,
  type SdkQuerySlice,
} from './sdk.ts'

// ---------------------------------------------------------------------------
// PowerPoint MCP v2 — 7 Orthogonal Tools
//   1. deck_status  (readOnly)
//   2. deck_read    (readOnly)
//   3. deck_edit    (mutating, destructiveHint: true)
//   4. deck_exec    (mutating, destructiveHint: true)
//   5. deck_render  (readOnly)
//   6. deck_check   (tiered quality gate + daemon-shared cross-family verdict)
//   7. deck_assets  (icons, image inspection, brand packs, offline patchDeck)
//
// Pure structured JSON responses (#107), 1-based slide numbers, MCP annotations (#52).
// ---------------------------------------------------------------------------

export const V2_TOOL_NAMES = [
  'deck_status',
  'deck_read',
  'deck_edit',
  'deck_exec',
  'deck_render',
  'deck_check',
  'deck_assets',
] as const

export interface RegisterV2ToolsOptions {
  bridge: BridgeClient
  serverVersion: string
  transportMode: string
  verdictStore?: VerdictStore
  allowRawOfficeJs?: boolean
  renderCacheDir?: string
}

const TargetSchema = z
  .object({
    presentationId: z.string().min(1).optional(),
    filePath: z.string().min(1).optional(),
  })
  .strict()
  .optional()
  .describe('Live presentationId or { filePath }')

const SlidesSelectSchema = z
  .union([z.string().min(1), z.array(z.number().int().min(1)).min(1)])
  .optional()
  .describe('1-based slides ("1-3,5" or [1,2])')

const ExpectedRevisionSchema = z
  .union([z.number().int().min(0), z.string().min(1)])
  .optional()
  .describe('Revision CAS guard')

const DECK_LEVEL_LIVE_UNSUPPORTED_OPS = new Set(['hideSlide', 'unhideSlide', 'setThemeColors', 'setThemeFonts'])
const MAX_IMAGE_FETCH_BYTES = 20 * 1024 * 1024 // 20 MiB
const MAX_SEARCH_REGEX_LEN = 256

function parseExpectedLiveRevision(rev: number | string | undefined): number | undefined {
  if (rev === undefined) return undefined
  if (typeof rev === 'number') return rev
  const match = /^live-r(\d+)$/.exec(rev.trim())
  if (match) return Number.parseInt(match[1]!, 10)
  if (/^\d+$/.test(rev.trim())) return Number.parseInt(rev.trim(), 10)
  throw new Error(`INVALID_EXPECTED_REVISION: Expected numeric revision or "live-r<N>", got "${rev}"`)
}

function jsonOk(payload: unknown) {
  return {
    content: [{ type: 'text' as const, text: JSON.stringify(payload) }],
  }
}

function jsonError(code: string, message: string, details?: Record<string, unknown>) {
  return {
    isError: true as const,
    content: [
      {
        type: 'text' as const,
        text: JSON.stringify({
          ok: false,
          code,
          message,
          ...(details ? { details } : {}),
        }),
      },
    ],
  }
}

function classifyError(err: unknown): { code: string; message: string; details?: Record<string, unknown> } {
  // P1-11: Preserve structured bridge CommandOutcomeError safety metadata through MCP
  if (err instanceof CommandOutcomeError) {
    if (err.outcome === 'unknown') {
      return {
        code: 'COMMAND_OUTCOME_UNKNOWN',
        message: err.message,
        details: {
          outcome: 'unknown',
          safeToRetry: false,
          requiresFreshRead: true,
        },
      }
    }
    return {
      code: 'COMMAND_NEVER_STARTED',
      message: err.message,
      details: {
        outcome: 'never-started',
        safeToRetry: true,
        requiresFreshRead: false,
      },
    }
  }
  const msg = err instanceof Error ? err.message : String(err)
  const prefixMatch = /^([A-Z][A-Z0-9_]{2,}):\s*(.*)$/.exec(msg)
  if (prefixMatch) {
    const code = prefixMatch[1]!
    const message = prefixMatch[2] || msg
    if (code === 'STALE_REVISION') {
      return { code, message, details: { safeToRetry: false, requiresFreshRead: true } }
    }
    return { code, message }
  }
  return { code: 'TOOL_ERROR', message: msg }
}

const MAX_XML_PART_FILE_BYTES = 100 * 1024 * 1024 // 100 MiB zip ceiling

function assertSafePartPath(partPath: string): void {
  if (!partPath || partPath.startsWith('/') || partPath.includes('..') || partPath.includes('\\')) {
    throw new Error(`INVALID_PART_PATH: Part path "${partPath}" must be a relative OOXML entry without traversal`)
  }
}

async function readOoxmlPartFromBuffer(buf: Buffer, partPath: string, label: string): Promise<string> {
  assertSafePartPath(partPath)
  const zip = await JSZip.loadAsync(buf)
  await validateZipLimits(zip)
  const entry = zip.file(partPath)
  if (!entry) {
    throw new Error(`PART_NOT_FOUND: OOXML part "${partPath}" does not exist in ${label}`)
  }
  return entry.async('string')
}

async function readOoxmlPartFromFile(filePath: string, partPath: string): Promise<string> {
  assertSafePartPath(partPath)
  const abs = resolve(filePath)
  if (!existsSync(abs)) {
    throw new Error(`FILE_NOT_FOUND: "${abs}" does not exist`)
  }
  const st = statSync(abs)
  if (st.size > MAX_XML_PART_FILE_BYTES) {
    throw new Error(`FILE_TOO_LARGE: "${abs}" (${st.size} bytes) exceeds ${MAX_XML_PART_FILE_BYTES}-byte limit`)
  }
  return readOoxmlPartFromBuffer(readFileSync(abs), partPath, `"${abs}"`)
}

// ---------------------------------------------------------------------------
// Server-side Media/Icon preparation & OOXML Notes/Chart Plan Executor
// ---------------------------------------------------------------------------

async function fetchBufferWithLimit(url: string, maxBytes: number): Promise<Buffer> {
  const controller = new AbortController()
  const timer = setTimeout(() => controller.abort(), 15_000)
  try {
    const resp = await fetch(url, { signal: controller.signal })
    if (!resp.ok) {
      throw new Error(`MEDIA_FETCH_FAILED: HTTP ${resp.status} ${resp.statusText} for ${url}`)
    }
    const buf = Buffer.from(await resp.arrayBuffer())
    if (buf.byteLength > maxBytes) {
      throw new Error(`MEDIA_TOO_LARGE: Downloaded asset (${buf.byteLength} bytes) exceeds ${maxBytes}-byte limit`)
    }
    return buf
  } finally {
    clearTimeout(timer)
  }
}

async function prepareAddinBatchOp(op: BatchOp): Promise<Record<string, unknown>> {
  if (op.op === 'insertImage') {
    let rawBuf: Buffer
    if (op.sourceType === 'file') {
      // Validate existence, format, and size via inspectLocalImage before reading
      inspectLocalImage(op.source)
      rawBuf = readFileSync(resolve(op.source))
    } else if (op.sourceType === 'url') {
      rawBuf = await fetchBufferWithLimit(op.source, MAX_IMAGE_FETCH_BYTES)
    } else {
      rawBuf = Buffer.from(op.source, 'base64')
      if (rawBuf.byteLength === 0 || rawBuf.byteLength > MAX_IMAGE_FETCH_BYTES) {
        throw new Error(`INVALID_IMAGE_DATA: Base64 image payload must be 1..${MAX_IMAGE_FETCH_BYTES} bytes`)
      }
    }
    let base64Data = rawBuf.toString('base64')
    if (op.color) {
      const svgText = rawBuf.toString('utf8')
      if (!svgText.trimStart().startsWith('<svg') && !svgText.trimStart().startsWith('<?xml')) {
        throw new Error('INVALID_IMAGE_COLOR: color tinting is only supported for SVG images')
      }
      base64Data = Buffer.from(recolorSvg(svgText, op.color), 'utf8').toString('base64')
    }
    return {
      op: 'insertImage',
      ...(op.slide !== undefined ? { slide: op.slide } : {}),
      ...(op.slideId ? { slideId: op.slideId } : {}),
      base64Data,
      ...(op.left !== undefined ? { left: op.left } : {}),
      ...(op.top !== undefined ? { top: op.top } : {}),
      ...(op.width !== undefined ? { width: op.width } : {}),
      ...(op.height !== undefined ? { height: op.height } : {}),
    }
  }

  if (op.op === 'insertIcon') {
    let svgUrl: string
    let resolvedIconId: string
    if (op.iconId) {
      const parsed = parseIconId(op.iconId)
      svgUrl = buildSvgUrl(parsed.snakeName, parsed.isMono)
      resolvedIconId = op.iconId
    } else {
      const matches = await searchIcons(op.query!, 1, op.style)
      if (matches.length === 0) {
        throw new Error(`ICON_NOT_FOUND: No Fluent UI icon matched query "${op.query}"`)
      }
      svgUrl = matches[0]!.svgUrl
      resolvedIconId = matches[0]!.id
    }
    const svgBuf = await fetchBufferWithLimit(svgUrl, 2 * 1024 * 1024)
    let svgText = svgBuf.toString('utf8')
    if (op.color) {
      svgText = recolorSvg(svgText, op.color)
    }
    return {
      op: 'insertImage',
      ...(op.slide !== undefined ? { slide: op.slide } : {}),
      ...(op.slideId ? { slideId: op.slideId } : {}),
      base64Data: Buffer.from(svgText, 'utf8').toString('base64'),
      iconId: resolvedIconId,
      ...(op.left !== undefined ? { left: op.left } : {}),
      ...(op.top !== undefined ? { top: op.top } : {}),
      ...(op.width !== undefined ? { width: op.width } : {}),
      ...(op.height !== undefined ? { height: op.height } : {}),
    }
  }

  return { ...op }
}

/**
 * Resolve a slide reference (`slide` 1-based or `slideId` including `$created:N` / `$lastCreated`)
 * and export the single slide's OOXML zip base64 via Office.js `slide.exportAsBase64()`.
 */
async function exportSingleLiveSlideForOoxml(
  bridge: BridgeClient,
  presentationId: string,
  targetRef: { slide?: number; slideId?: string },
): Promise<{ base64: string; slideId: string; slideIndex: number }> {
  const code = `
const slides = context.presentation.slides;
slides.load('items');
await context.sync();
let slide = null;
let slideIndex = -1;
const reqSlideId = ${JSON.stringify(targetRef.slideId ?? null)};
const reqSlideNum = ${JSON.stringify(targetRef.slide ?? null)};
if (reqSlideId) {
  for (let i = 0; i < slides.items.length; i++) {
    if (slides.items[i].id === reqSlideId) {
      slide = slides.items[i];
      slideIndex = i;
      break;
    }
  }
  if (!slide) throw new Error('Slide id "' + reqSlideId + '" not found');
} else {
  const idx = (reqSlideNum || 1) - 1;
  if (idx < 0 || idx >= slides.items.length) {
    throw new Error('Slide ' + reqSlideNum + ' out of range (1..' + slides.items.length + ')');
  }
  slide = slides.items[idx];
  slideIndex = idx;
}
if (typeof slide.exportAsBase64 !== 'function') {
  throw new Error('UNSUPPORTED_HOST_CAPABILITY: PowerPointApi 1.8 slide.exportAsBase64 is not supported on this host');
}
if (typeof context.presentation.insertSlidesFromBase64 !== 'function') {
  throw new Error('UNSUPPORTED_HOST_CAPABILITY: PowerPointApi 1.8 insertSlidesFromBase64 is not supported on this host');
}
const exported = slide.exportAsBase64();
await context.sync();
return { base64: exported.value, slideId: slide.id, slideIndex };
`
  const res = await bridge.sendCommand('executeCode', { code }, presentationId)
  const data = res.data as { base64?: string; slideId?: string; slideIndex?: number } | null
  if (!data || typeof data.base64 !== 'string' || typeof data.slideId !== 'string') {
    throw new Error('SLIDE_EXPORT_FAILED: Live PowerPoint did not return valid single-slide OOXML base64')
  }
  return { base64: data.base64, slideId: data.slideId, slideIndex: data.slideIndex ?? 0 }
}

/**
 * Atomic insert-before-delete reimport of a patched single slide (CH05):
 * 1. Insert modified slide right after the original (`targetSlideId: originalSlideId`).
 * 2. Verify slide count increased by 1 and identify the new slide's stable ID.
 * 3. Delete the original slide ONLY after insertion succeeds, verifying slide count restored.
 */
async function reimportSingleLiveSlideAtomic(
  bridge: BridgeClient,
  presentationId: string,
  originalSlideId: string,
  modifiedBase64: string,
  expectedRevision?: number,
): Promise<{ newSlideId: string; revision: number }> {
  const code = `
const slides = context.presentation.slides;
slides.load('items');
await context.sync();
const countBefore = slides.items.length;
const beforeIds = new Set(slides.items.map((s) => s.id));
let originalSlide = null;
for (let i = 0; i < slides.items.length; i++) {
  if (slides.items[i].id === ${JSON.stringify(originalSlideId)}) {
    originalSlide = slides.items[i];
    break;
  }
}
if (!originalSlide) {
  throw new Error('Original slide "' + ${JSON.stringify(originalSlideId)} + '" not found for atomic reimport');
}
if (typeof context.presentation.insertSlidesFromBase64 !== 'function') {
  throw new Error('UNSUPPORTED_HOST_CAPABILITY: PowerPointApi 1.8 insertSlidesFromBase64 is not supported on this host');
}
// Step 1: Insert modified slide BEFORE deleting original (CH05 atomicity)
context.presentation.insertSlidesFromBase64(${JSON.stringify(modifiedBase64)}, {
  formatting: 'KeepSourceFormatting',
  targetSlideId: originalSlide.id,
});
await context.sync();
slides.load('items');
await context.sync();
if (slides.items.length !== countBefore + 1) {
  throw new Error('Atomic reimport insert failed: expected ' + (countBefore + 1) + ' slides, got ' + slides.items.length);
}
const inserted = slides.items.find((s) => !beforeIds.has(s.id));
const newSlideId = inserted ? inserted.id : slides.items[slides.items.length - 1].id;

// Step 2: Delete original slide now that replacement is safely present
let delTarget = null;
for (let j = 0; j < slides.items.length; j++) {
  if (slides.items[j].id === ${JSON.stringify(originalSlideId)}) {
    delTarget = slides.items[j];
    break;
  }
}
if (delTarget) {
  delTarget.delete();
  await context.sync();
}
slides.load('items');
await context.sync();
if (slides.items.length !== countBefore) {
  throw new Error('Atomic reimport cleanup failed: expected ' + countBefore + ' slides, got ' + slides.items.length);
}
return { newSlideId, slideCount: slides.items.length };
`
  try {
    const tx = await bridge.executeTransaction({
      action: 'executeCode',
      params: { code },
      presentationId,
      ...(expectedRevision !== undefined ? { expectedRevision } : {}),
      mutating: true,
    })
    const data = (tx.data ?? {}) as { newSlideId?: string }
    return {
      newSlideId: data.newSlideId ?? originalSlideId,
      revision: tx.revision,
    }
  } catch (err) {
    // P1-G1: Distinguish pre-mutation rejections from potentially applied OOXML mutations.
    // `bridge.executeTransaction(..., mutating: true)` conservatively advances the revision
    // on ANY failure that is not definitely never-started or a pre-dispatch STALE_REVISION.
    // Wrap ordinary post-dispatch errors (e.g. cleanup failure after replacement slide insert)
    // in CommandOutcomeError('unknown') so recovery metadata is ALWAYS populated.
    if (err instanceof CommandOutcomeError) throw err
    const msg = err instanceof Error ? err.message : String(err)
    if (msg.startsWith('STALE_REVISION:')) throw err
    throw new CommandOutcomeError(
      'unknown',
      `OOXML slide reimport failed after dispatch (slide state may have partially mutated): ${msg}`,
    )
  }
}

async function applyOoxmlOpOnLiveSlide(
  bridge: BridgeClient,
  presentationId: string,
  op: Extract<BatchOp, { op: 'setNotes' | 'insertChart' }>,
  resolvedRef: { slide?: number; slideId?: string },
  expectedRevision?: number,
): Promise<{ slideId: string; newSlideId: string; revision: number; extra: Record<string, unknown> }> {
  const exported = await exportSingleLiveSlideForOoxml(bridge, presentationId, resolvedRef)
  const { zip } = await extractZipFiles(exported.base64)

  let files: Record<string, string>
  let extra: Record<string, unknown>

  if (op.op === 'setNotes') {
    const relsPath = 'ppt/slides/_rels/slide1.xml.rels'
    const slideRelsXml = zip.file(relsPath)
      ? await zip.file(relsPath)!.async('string')
      : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
    files = buildNotesInjection(slideRelsXml, op.text)
    extra = { notesLength: op.text.length }
  } else {
    // op.op === 'insertChart' — reuses proven server/chart-builder.ts OOXML generator
    const existingPaths = listZipPaths(zip)
    const chartNums = existingPaths
      .filter((p) => p.startsWith('ppt/charts/chart') && p.endsWith('.xml'))
      .map((p) => {
        const m = p.match(/chart(\d+)\.xml$/)
        return m ? Number(m[1]) : 0
      })
    const nextChartNum = chartNums.length > 0 ? Math.max(...chartNums) + 1 : 1
    const chartFileName = `chart${nextChartNum}.xml`
    const chartZipPath = `ppt/charts/${chartFileName}`

    const relsPath = 'ppt/slides/_rels/slide1.xml.rels'
    const relsContent = zip.file(relsPath)
      ? await zip.file(relsPath)!.async('string')
      : '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
    const rIdNums = [...relsContent.matchAll(/Id="rId(\d+)"/g)].map((m) => Number(m[1]))
    const rId = `rId${(rIdNums.length > 0 ? Math.max(...rIdNums) : 0) + 1}`

    const chartXml = buildChartXml(op.chartType, op.title, op.categories, op.series, op.options)
    const slideXmlPath = 'ppt/slides/slide1.xml'
    const slideXmlEntry = zip.file(slideXmlPath)
    if (!slideXmlEntry) {
      throw new Error('INVALID_SLIDE_ZIP: Exported single slide zip missing ppt/slides/slide1.xml')
    }
    const slideXml = await slideXmlEntry.async('string')
    const emuPos = resolveChartPosition({
      ...(op.left !== undefined ? { left: op.left } : {}),
      ...(op.top !== undefined ? { top: op.top } : {}),
      ...(op.width !== undefined ? { width: op.width } : {}),
      ...(op.height !== undefined ? { height: op.height } : {}),
    })
    const shapeIds = [...slideXml.matchAll(/id="(\d+)"/g)].map((m) => Number(m[1]))
    const nextShapeId = shapeIds.length > 0 ? Math.max(...shapeIds) + 1 : 100
    const graphicFrame = buildGraphicFrame(rId, emuPos, `Chart ${nextChartNum}`, nextShapeId)
    const modifiedSlideXml = slideXml.replace('</p:spTree>', `${graphicFrame}</p:spTree>`)
    const relEntry = buildChartRelationship(rId, `../charts/${chartFileName}`)
    const modifiedRels = relsContent.replace('</Relationships>', `${relEntry}</Relationships>`)

    files = {
      [slideXmlPath]: modifiedSlideXml,
      [chartZipPath]: chartXml,
      [relsPath]: modifiedRels,
    }
    extra = {
      chartType: op.chartType,
      title: op.title,
      chartFile: chartZipPath,
      seriesCount: op.series.length,
    }
  }

  const { base64: modifiedBase64 } = await buildEditedZipBase64(exported.base64, files)
  const reimported = await reimportSingleLiveSlideAtomic(
    bridge,
    presentationId,
    exported.slideId,
    modifiedBase64,
    expectedRevision,
  )
  return {
    slideId: exported.slideId,
    newSlideId: reimported.newSlideId,
    revision: reimported.revision,
    extra,
  }
}

interface PlanExecutionOutcome {
  presentationId: string
  revision: number
  completed: Array<Record<string, unknown>>
  failed: Record<string, unknown> | null
  unknownOutcome: Array<{ batchIndex: number; publicOpIndex: number; op: string }>
  unattempted: Array<{ batchIndex: number; publicOpIndex: number; op: string }>
  partiallyCompletedPublicOpIndices: number[]
  errorCode?: string
  safeToRetry?: boolean
  requiresFreshRead?: boolean
}

function isOoxmlOp(op: BatchOp): op is Extract<BatchOp, { op: 'setNotes' | 'insertChart' }> {
  return op.op === 'setNotes' || op.op === 'insertChart'
}

const LIVE_SLIDE_IDS_SNAPSHOT_CODE = `
const slides = context.presentation.slides;
slides.load('items');
await context.sync();
return slides.items.map((s) => String(s.id));
`

/**
 * Execute a validated plan of Office.js batch ops + OOXML ops (`setNotes`, `insertChart`)
 * with stable 1-based numeric slide-ID snapshot across all segments, `$created:N` ref tracking,
 * replacement-ID aliasing after OOXML reimport, CAS revision threading, structured outcome-unknown
 * safety metadata, and exact `publicOpIndex` <-> `batchIndex` mapping.
 */
async function executeValidatedPlan(params: {
  bridge: BridgeClient
  ops: BatchOp[]
  opIndexMap: number[]
  presentationId?: string
  expectedRevision?: number
}): Promise<PlanExecutionOutcome> {
  const { bridge, ops, opIndexMap } = params
  const refIdToSlideId = new Map<string, string>()
  const slideIdAliases = new Map<string, string>()
  let lastCreatedSlideId: string | null = null
  let activePresentationId = params.presentationId
  let currentExpectedRev = params.expectedRevision
  let latestRevision = params.expectedRevision ?? 0
  let outcomeErrorCode: string | undefined
  let outcomeSafeToRetry: boolean | undefined
  let outcomeRequiresFreshRead: boolean | undefined

  const completed: Array<Record<string, unknown>> = []
  let failed: Record<string, unknown> | null = null
  const unknownOutcome: Array<{ batchIndex: number; publicOpIndex: number; op: string }> = []
  const unattempted: Array<{ batchIndex: number; publicOpIndex: number; op: string }> = []

  const followAlias = (id: string): string => {
    let cur = id
    const seen = new Set<string>()
    while (slideIdAliases.has(cur) && !seen.has(cur)) {
      seen.add(cur)
      cur = slideIdAliases.get(cur)!
    }
    return cur
  }

  // P1-A: Capture ONE initial 1-based slide-ID snapshot before executing any segment whenever
  // the plan uses numeric `slide` references, so deletions, reorders, and OOXML reimports in
  // earlier segments never shift what later numeric `slide` references target.
  let initialSlideIds: string[] | null = null
  const hasNumericSlideRef = ops.some((op) => 'slide' in op && typeof op.slide === 'number')
  if (hasNumericSlideRef) {
    const snapRes = await bridge.sendCommand(
      'executeCode',
      { code: LIVE_SLIDE_IDS_SNAPSHOT_CODE },
      activePresentationId,
    )
    activePresentationId = snapRes.presentationId
    latestRevision = snapRes.revision
    initialSlideIds = Array.isArray(snapRes.data) ? snapRes.data.map((id) => String(id)) : []
  }

  const resolveOpSlideRef = <T extends Record<string, unknown>>(opObj: T): T => {
    const out: Record<string, unknown> = { ...opObj }
    if (typeof out.slideId === 'string') {
      if (out.slideId === '$lastCreated' && lastCreatedSlideId) {
        out.slideId = followAlias(lastCreatedSlideId)
      } else if (refIdToSlideId.has(out.slideId)) {
        out.slideId = followAlias(refIdToSlideId.get(out.slideId)!)
      } else {
        out.slideId = followAlias(out.slideId)
      }
    } else if (typeof out.slide === 'number' && initialSlideIds !== null) {
      const targetId = initialSlideIds[out.slide - 1]
      if (!targetId) {
        throw new Error(
          `SLIDE_NOT_FOUND: Slide ${out.slide} is out of range (presentation had ${initialSlideIds.length} slides at operation start)`,
        )
      }
      out.slideId = followAlias(targetId)
      delete out.slide
    }
    if (typeof out.insertAfterSlideId === 'string') {
      if (out.insertAfterSlideId === '$lastCreated' && lastCreatedSlideId) {
        out.insertAfterSlideId = followAlias(lastCreatedSlideId)
      } else if (refIdToSlideId.has(out.insertAfterSlideId)) {
        out.insertAfterSlideId = followAlias(refIdToSlideId.get(out.insertAfterSlideId)!)
      } else {
        out.insertAfterSlideId = followAlias(out.insertAfterSlideId)
      }
    }
    return out as T
  }

  const markRangeUnattempted = (fromIdx: number, toExclusive: number) => {
    for (let u = fromIdx; u < toExclusive; u++) {
      unattempted.push({
        batchIndex: u,
        publicOpIndex: opIndexMap[u] ?? u,
        op: ops[u]!.op,
      })
    }
  }

  const markRangeUnknownOutcome = (fromIdx: number, toExclusive: number) => {
    for (let u = fromIdx; u < toExclusive; u++) {
      unknownOutcome.push({
        batchIndex: u,
        publicOpIndex: opIndexMap[u] ?? u,
        op: ops[u]!.op,
      })
    }
  }

  const markRemainingUnattempted = (fromIdx: number) => {
    markRangeUnattempted(fromIdx, ops.length)
  }

  const refreshAuthoritativeRevision = async () => {
    if (!activePresentationId) return
    try {
      latestRevision = await bridge.getRevision(activePresentationId)
    } catch {
      // Keep last known revision if bridge is unreachable
    }
  }

  let cursor = 0
  while (cursor < ops.length) {
    const current = ops[cursor]!

    if (isOoxmlOp(current)) {
      // Resolve target presentation ID if this is the very first op
      if (!activePresentationId) {
        const list = await bridge.listPresentations()
        if (list.length === 1) {
          activePresentationId = list[0]!.presentationId
        } else if (list.length === 0) {
          throw new Error('NO_PRESENTATION: No live PowerPoint presentation connected')
        } else {
          throw new Error(
            `AMBIGUOUS_TARGET: Multiple presentations connected (${list.map((p) => p.presentationId).join(', ')}); pass target.presentationId`,
          )
        }
      }

      const origRefToken = typeof current.slideId === 'string' ? current.slideId : null
      try {
        const resolved = resolveOpSlideRef(current)
        const ooxmlRes = await applyOoxmlOpOnLiveSlide(
          bridge,
          activePresentationId,
          resolved,
          {
            ...(resolved.slide !== undefined ? { slide: resolved.slide } : {}),
            ...(resolved.slideId ? { slideId: resolved.slideId } : {}),
          },
          currentExpectedRev,
        )
        latestRevision = ooxmlRes.revision
        currentExpectedRev = ooxmlRes.revision
        // Update replacement-ID alias & symbolic ref mappings when reimport assigns a new slide ID
        if (ooxmlRes.newSlideId && ooxmlRes.slideId && ooxmlRes.newSlideId !== ooxmlRes.slideId) {
          slideIdAliases.set(ooxmlRes.slideId, ooxmlRes.newSlideId)
        }
        if (origRefToken && (origRefToken === '$lastCreated' || origRefToken.startsWith('$created:'))) {
          refIdToSlideId.set(origRefToken, ooxmlRes.newSlideId)
          if (lastCreatedSlideId === ooxmlRes.slideId) lastCreatedSlideId = ooxmlRes.newSlideId
        }
        for (const [k, v] of refIdToSlideId.entries()) {
          if (v === ooxmlRes.slideId) refIdToSlideId.set(k, ooxmlRes.newSlideId)
        }
        completed.push({
          batchIndex: cursor,
          publicOpIndex: opIndexMap[cursor] ?? cursor,
          op: current.op,
          slideId: ooxmlRes.newSlideId,
          ...ooxmlRes.extra,
        })
        cursor++
      } catch (err) {
        // P1-G / P1-G1: Preserve structured retry-safety metadata and fetch authoritative revision
        const classified = classifyError(err)
        await refreshAuthoritativeRevision()
        const isUnknownOutcome = err instanceof CommandOutcomeError && err.outcome === 'unknown'
        const safeToRetry =
          typeof classified.details?.safeToRetry === 'boolean' ? classified.details.safeToRetry : !isUnknownOutcome
        const requiresFreshRead =
          typeof classified.details?.requiresFreshRead === 'boolean'
            ? classified.details.requiresFreshRead
            : isUnknownOutcome
        outcomeErrorCode = classified.code
        outcomeSafeToRetry = safeToRetry
        outcomeRequiresFreshRead = requiresFreshRead
        if (isUnknownOutcome) {
          markRangeUnknownOutcome(cursor, cursor + 1)
        }
        failed = {
          batchIndex: cursor,
          publicOpIndex: opIndexMap[cursor] ?? cursor,
          op: current.op,
          code: classified.code,
          message: classified.message,
          safeToRetry,
          requiresFreshRead,
        }
        markRemainingUnattempted(cursor + 1)
        break
      }
      continue
    }

    // Collect contiguous non-OOXML Office.js batch segment
    const segStart = cursor
    while (cursor < ops.length && !isOoxmlOp(ops[cursor]!)) {
      cursor++
    }
    const segOps = ops.slice(segStart, cursor)

    // Prepare media/icon ops server-side before dispatching the segment
    const preparedSeg: Array<Record<string, unknown>> = []
    let prepFailed = false
    for (let s = 0; s < segOps.length; s++) {
      const globalIdx = segStart + s
      try {
        const prepared = await prepareAddinBatchOp(resolveOpSlideRef(segOps[s]!))
        preparedSeg.push(prepared)
      } catch (prepErr) {
        // P2-C: The entire segment was undispatched, so account for ops BOTH before and after globalIdx!
        const classified = classifyError(prepErr)
        outcomeErrorCode = classified.code
        outcomeSafeToRetry = true
        failed = {
          batchIndex: globalIdx,
          publicOpIndex: opIndexMap[globalIdx] ?? globalIdx,
          op: segOps[s]!.op,
          code: classified.code,
          message: classified.message,
          safeToRetry: true,
        }
        markRangeUnattempted(segStart, globalIdx)
        markRemainingUnattempted(globalIdx + 1)
        prepFailed = true
        break
      }
    }
    if (prepFailed) break

    let tx: Awaited<ReturnType<BridgeClient['executeTransaction']>>
    try {
      tx = await bridge.executeTransaction({
        action: 'executeBatch',
        params: { ops: preparedSeg },
        ...(activePresentationId ? { presentationId: activePresentationId } : {}),
        ...(currentExpectedRev !== undefined ? { expectedRevision: currentExpectedRev } : {}),
        mutating: true,
      })
    } catch (txErr) {
      // P1-NEW-01: ALWAYS apply structured segment accounting whether earlier segments completed or not,
      // so a failing first multi-op segment distinguishes dispatched unknownOutcome ops from undispatched unattempted ops!
      const classified = classifyError(txErr)
      await refreshAuthoritativeRevision()
      const isNeverStarted = txErr instanceof CommandOutcomeError && txErr.outcome === 'never-started'
      const isPreDispatch = isNeverStarted || (txErr instanceof Error && txErr.message.startsWith('STALE_REVISION:'))
      if (isPreDispatch) {
        const safeToRetry = isNeverStarted
        const requiresFreshRead = !isNeverStarted
        outcomeErrorCode = classified.code
        outcomeSafeToRetry = safeToRetry
        outcomeRequiresFreshRead = requiresFreshRead
        failed = {
          batchIndex: segStart,
          publicOpIndex: opIndexMap[segStart] ?? segStart,
          op: segOps[0]!.op,
          code: classified.code,
          message: classified.message,
          safeToRetry,
          requiresFreshRead,
        }
        markRemainingUnattempted(segStart + 1)
      } else {
        // Every operation in an uncertain dispatched segment may have executed on the host.
        // Mark the entire dispatched segment as `unknownOutcome` and ONLY genuinely undispatched later
        // segments as `unattempted`!
        const errorCode = classified.code === 'TOOL_ERROR' ? 'COMMAND_OUTCOME_UNKNOWN' : classified.code
        outcomeErrorCode = errorCode
        outcomeSafeToRetry = false
        outcomeRequiresFreshRead = true
        markRangeUnknownOutcome(segStart, segStart + segOps.length)
        failed = {
          batchIndex: segStart,
          publicOpIndex: opIndexMap[segStart] ?? segStart,
          op: segOps[0]!.op,
          segmentEndBatchIndex: segStart + segOps.length - 1,
          code: errorCode,
          message: classified.message,
          safeToRetry: false,
          requiresFreshRead: true,
        }
        markRemainingUnattempted(segStart + segOps.length)
      }
      break
    }
    activePresentationId = tx.presentationId
    latestRevision = tx.revision
    currentExpectedRev = tx.revision

    const batchData = (tx.data ?? {}) as {
      completed?: Array<Record<string, unknown>>
      failed?: { index?: number; op?: string; message?: string } | null
      unattempted?: number[]
    }

    for (const item of batchData.completed ?? []) {
      const localIdx = typeof item.index === 'number' ? item.index : 0
      const globalIdx = segStart + localIdx
      if (typeof item.slideId === 'string') {
        const origOp = segOps[localIdx]
        if (origOp && (origOp.op === 'addSlide' || origOp.op === 'duplicateSlide')) {
          lastCreatedSlideId = item.slideId
          if (origOp.refId) {
            refIdToSlideId.set(origOp.refId, item.slideId)
          }
        }
      }
      completed.push({
        ...item,
        batchIndex: globalIdx,
        publicOpIndex: opIndexMap[globalIdx] ?? globalIdx,
      })
    }

    if (batchData.failed) {
      const localFailIdx = typeof batchData.failed.index === 'number' ? batchData.failed.index : 0
      const globalFailIdx = segStart + localFailIdx
      failed = {
        ...batchData.failed,
        batchIndex: globalFailIdx,
        publicOpIndex: opIndexMap[globalFailIdx] ?? globalFailIdx,
      }
      markRemainingUnattempted(globalFailIdx + 1)
      break
    }
  }

  // Identify any public op (e.g. a `compose` op) that partially completed before failing
  const completedPublicSet = new Set(completed.map((c) => c.publicOpIndex as number))
  const unattemptedOrFailedPublicSet = new Set([
    ...unattempted.map((u) => u.publicOpIndex),
    ...unknownOutcome.map((u) => u.publicOpIndex),
  ])
  if (failed && typeof failed.publicOpIndex === 'number') {
    unattemptedOrFailedPublicSet.add(failed.publicOpIndex)
  }
  const partiallyCompletedPublicOpIndices = [...completedPublicSet]
    .filter((idx) => unattemptedOrFailedPublicSet.has(idx))
    .sort((a, b) => a - b)

  return {
    presentationId: activePresentationId ?? '',
    revision: latestRevision,
    completed,
    failed,
    unknownOutcome,
    unattempted,
    partiallyCompletedPublicOpIndices,
    ...(outcomeErrorCode ? { errorCode: outcomeErrorCode } : {}),
    ...(outcomeSafeToRetry !== undefined ? { safeToRetry: outcomeSafeToRetry } : {}),
    ...(outcomeRequiresFreshRead !== undefined ? { requiresFreshRead: outcomeRequiresFreshRead } : {}),
  }
}

// ---------------------------------------------------------------------------
// Register the 7 Orthogonal v2 MCP Tools
// ---------------------------------------------------------------------------

export function registerV2Tools(server: McpServer, options: RegisterV2ToolsOptions): { verdictStore: VerdictStore } {
  const localVerdictStore = options.verdictStore ?? new VerdictStore()

  // P1-NEW-01: Always invalidate local verdicts and attempt remote daemon invalidation
  // without ever letting a secondary IPC disconnect mask an uncertain mutation outcome.
  // (`runPoolTransaction` already invalidates daemon-side verdicts on both success and
  // post-dispatch error, and a crashed daemon loses its in-memory verdicts automatically.)
  const invalidateLiveVerdictsSafely = async (presentationId: string): Promise<void> => {
    localVerdictStore.invalidate(`live:${presentationId}`)
    try {
      await options.bridge.invalidateVerdicts(`live:${presentationId}`)
    } catch {
      // Preserve primary mutation outcome and retry-safety metadata
    }
  }

  // -------------------------------------------------------------------------
  // 1. deck_status (readOnly)
  // -------------------------------------------------------------------------
  server.registerTool(
    'deck_status',
    {
      description: '5-layer health diagnostics (server, daemon, addin, powerpoint, deck) and open presentations.',
      inputSchema: {
        probeCapabilities: z.boolean().optional(),
      },
      annotations: { readOnlyHint: true, idempotentHint: true, openWorldHint: false },
    },
    async ({ probeCapabilities }) => {
      try {
        const report = await diagnoseBridgeStatus({
          bridge: options.bridge,
          serverVersion: options.serverVersion,
          transportMode: options.transportMode,
          probeCapabilities: probeCapabilities ?? true,
        })
        return jsonOk(report)
      } catch (err) {
        const e = classifyError(err)
        return jsonError(e.code, e.message, e.details)
      }
    },
  )

  // -------------------------------------------------------------------------
  // 2. deck_read (readOnly)
  // -------------------------------------------------------------------------
  server.registerTool(
    'deck_read',
    {
      description: 'Read live or .pptx deck views: summary, slide, layouts, theme, notes, search, sdk, xml.',
      inputSchema: {
        view: z.enum(['summary', 'slide', 'layouts', 'theme', 'notes', 'search', 'sdk', 'xml']).default('summary'),
        target: TargetSchema,
        slides: SlidesSelectSchema,
        fields: z.array(z.string().min(1)).optional(),
        query: z.string().optional(),
        regex: z.boolean().optional(),
        partPath: z.string().optional(),
      },
      annotations: { readOnlyHint: true, idempotentHint: true, openWorldHint: false },
    },
    async ({ view, target, slides, fields, query, regex, partPath }) => {
      try {
        if (view === 'sdk') {
          const validSlices = new Set<SdkQuerySlice>([
            'all',
            'slide',
            'layout',
            'shapes',
            'tables',
            'charts',
            'media',
            'notes',
          ])
          const slice = query && validSlices.has(query as SdkQuerySlice) ? (query as SdkQuerySlice) : 'all'
          return jsonOk(getSdkReference(slice))
        }

        if (view === 'xml') {
          if (!partPath) {
            return jsonError('MISSING_PART_PATH', 'view="xml" requires partPath (e.g. "ppt/slides/slide1.xml")')
          }
          if (target?.filePath) {
            const xml = await readOoxmlPartFromFile(target.filePath, partPath)
            return jsonOk({ source: 'file', filePath: resolve(target.filePath), partPath, xml })
          }
          // P1-08: Prefer current live in-memory OOXML export via getFileAsync first
          const liveExport = await exportLiveOoxmlBuffer(options.bridge, target?.presentationId)
          if (liveExport) {
            const xml = await readOoxmlPartFromBuffer(
              liveExport.buffer,
              partPath,
              `live presentation "${liveExport.presentationId}"`,
            )
            return jsonOk({
              source: 'live-ooxml',
              presentationId: liveExport.presentationId,
              revision: `live-r${liveExport.revision}`,
              partPath,
              xml,
            })
          }
          // Fallback to saved file on disk ONLY with explicit provenance + warning
          const presentations = await options.bridge.listPresentations().catch(() => [])
          const matched = target?.presentationId
            ? presentations.find((p) => p.presentationId === target.presentationId)
            : presentations[0]
          if (matched?.filePath && existsSync(matched.filePath)) {
            const xml = await readOoxmlPartFromFile(matched.filePath, partPath)
            return jsonOk({
              source: 'saved-file-on-disk',
              warning:
                'Live OOXML export (getFileAsync) is unavailable on this host; XML was read from the saved file on disk and may omit unsaved live edits.',
              presentationId: matched.presentationId,
              filePath: matched.filePath,
              partPath,
              xml,
            })
          }
          return jsonError(
            'UNSUPPORTED_LIVE_XML',
            'view="xml" requires live getFileAsync support, target.filePath, or a saved file-backed presentation.',
          )
        }

        const loaded = await loadDeckFromTarget(options.bridge, target)
        const { deck } = loaded

        if (view === 'summary') {
          return jsonOk({
            source: deck.source,
            ...(loaded.extractionMode ? { extractionMode: loaded.extractionMode } : {}),
            ...(loaded.presentationId ? { presentationId: loaded.presentationId } : {}),
            ...(deck.filePath ? { filePath: deck.filePath } : {}),
            revision: deck.revision,
            slideWidth: deck.slideWidth,
            slideHeight: deck.slideHeight,
            slideCount: deck.slides.length,
            themeResolved: deck.themeResolved,
            theme: {
              name: deck.theme.name,
              masterIndex: deck.theme.masterIndex,
              fonts: deck.theme.fonts,
              colors: deck.theme.colors,
            },
            themes: deck.themes.map((t) => ({
              name: t.name,
              masterIndex: t.masterIndex,
              fonts: t.fonts,
              colors: t.colors,
            })),
            slides: deck.slides.map((s) => {
              const titleShape =
                s.shapes.find((sh) => sh.placeholder?.type === 'title' || sh.placeholder?.type === 'ctrTitle') ??
                s.shapes.find((sh) => sh.text && sh.text.fullText.trim().length > 0)
              return {
                slide: s.slide,
                id: s.id,
                layout: s.layout,
                title: titleShape?.text?.fullText.trim().slice(0, 120) ?? '',
                shapeCount: s.shapes.length,
                hasNotes: Boolean(s.notes && s.notes.trim().length > 0),
                hidden: s.hidden,
                hiddenResolved: s.hiddenResolved,
              }
            }),
          })
        }

        if (view === 'layouts') {
          const placeholdersResolved = deck.placeholdersResolved !== false
          return jsonOk({
            source: deck.source,
            revision: deck.revision,
            placeholdersResolved,
            ...(!placeholdersResolved
              ? {
                  note: 'Office.js fallback does not expose layout placeholder catalogs; live OOXML export or offline .pptx read is required for placeholder geometry.',
                }
              : {}),
            layouts: deck.layouts,
          })
        }

        if (view === 'theme') {
          return jsonOk({
            source: deck.source,
            revision: deck.revision,
            themeResolved: deck.themeResolved,
            theme: deck.theme,
            themes: deck.themes,
          })
        }

        const selectedNumbers = parseSlideSelection(slides, deck.slides.length)
        const selectedSet = new Set(selectedNumbers)
        const selectedSlides = deck.slides.filter((s) => selectedSet.has(s.slide))

        if (view === 'notes') {
          const anyUnresolved = selectedSlides.some((s) => s.notesResolved === false)
          return jsonOk({
            source: deck.source,
            revision: deck.revision,
            notesResolved: !anyUnresolved,
            ...(anyUnresolved
              ? {
                  note: 'Office.js fallback cannot read speaker notes; live OOXML export or offline .pptx read is required.',
                }
              : {}),
            notes: selectedSlides.map((s) => ({
              slide: s.slide,
              id: s.id,
              notesResolved: s.notesResolved !== false,
              notes: s.notesResolved === false ? null : (s.notes ?? ''),
            })),
          })
        }

        if (view === 'search') {
          if (!query || query.trim().length === 0) {
            return jsonError('MISSING_QUERY', 'view="search" requires a non-empty query string')
          }
          let matcher: (text: string) => boolean
          if (regex) {
            if (query.length > MAX_SEARCH_REGEX_LEN) {
              return jsonError('INVALID_REGEX', `Regex pattern exceeds maximum length of ${MAX_SEARCH_REGEX_LEN} chars`)
            }
            let compiledRe: RegExp
            try {
              compiledRe = new RegExp(query, 'i')
            } catch (reErr) {
              return jsonError(
                'INVALID_REGEX',
                `Invalid regex pattern: ${reErr instanceof Error ? reErr.message : String(reErr)}`,
              )
            }
            matcher = (text: string) => compiledRe.test(text)
          } else {
            const needle = query.toLowerCase()
            matcher = (text: string) => text.toLowerCase().includes(needle)
          }

          const matches: Array<{
            slide: number
            location: 'shape' | 'notes' | 'table'
            shapeId?: string
            shapeName?: string
            snippet: string
          }> = []
          for (const s of selectedSlides) {
            if (s.notes && matcher(s.notes)) {
              matches.push({ slide: s.slide, location: 'notes', snippet: s.notes.slice(0, 200) })
            }
            for (const sh of s.shapes) {
              if (sh.text && matcher(sh.text.fullText)) {
                matches.push({
                  slide: s.slide,
                  location: 'shape',
                  shapeId: sh.id,
                  shapeName: sh.name,
                  snippet: sh.text.fullText.slice(0, 200),
                })
              }
              if (sh.table?.cells) {
                const flat = sh.table.cells.map((r) => r.join(' | ')).join('\n')
                if (matcher(flat)) {
                  matches.push({
                    slide: s.slide,
                    location: 'table',
                    shapeId: sh.id,
                    shapeName: sh.name,
                    snippet: flat.slice(0, 200),
                  })
                }
              }
            }
          }
          return jsonOk({
            source: deck.source,
            revision: deck.revision,
            query,
            regex: Boolean(regex),
            matchCount: matches.length,
            matches,
          })
        }

        // view === 'slide'
        const fieldSet = fields && fields.length > 0 ? new Set(fields) : null
        const projectedSlides = selectedSlides.map((s) => ({
          slide: s.slide,
          id: s.id,
          layout: s.layout,
          hidden: s.hidden,
          hiddenResolved: s.hiddenResolved,
          masterIndex: s.masterIndex,
          masterIndexResolved: s.masterIndexResolved,
          background: s.background,
          ...(s.notes ? { notes: s.notes } : {}),
          shapes: fieldSet
            ? s.shapes.map((sh) => {
                const rec: Record<string, unknown> = {}
                for (const [k, v] of Object.entries(sh)) {
                  if (fieldSet.has(k)) rec[k] = v
                }
                return rec
              })
            : s.shapes,
        }))

        return jsonOk({
          source: deck.source,
          ...(loaded.extractionMode ? { extractionMode: loaded.extractionMode } : {}),
          ...(loaded.presentationId ? { presentationId: loaded.presentationId } : {}),
          revision: deck.revision,
          slideWidth: deck.slideWidth,
          slideHeight: deck.slideHeight,
          themeResolved: deck.themeResolved,
          slides: projectedSlides,
        })
      } catch (err) {
        const e = classifyError(err)
        return jsonError(e.code, e.message, e.details)
      }
    },
  )

  // -------------------------------------------------------------------------
  // 3. deck_edit (mutating, destructiveHint: true)
  // -------------------------------------------------------------------------
  server.registerTool(
    'deck_edit',
    {
      description: 'Apply batched live edit ops or declarative compose templates with revision CAS and Tier-1 lint.',
      inputSchema: {
        ops: z.array(z.record(z.string(), z.unknown())).min(1).max(MAX_BATCH_COMMANDS),
        target: TargetSchema,
        expectedRevision: ExpectedRevisionSchema,
        skipLint: z.boolean().optional(),
        profile: z.record(z.string(), z.unknown()).optional(),
      },
      annotations: { readOnlyHint: false, destructiveHint: true, idempotentHint: false, openWorldHint: false },
    },
    async ({ ops, target, expectedRevision, skipLint, profile }) => {
      try {
        if (target?.filePath) {
          return jsonError(
            'UNSUPPORTED_TARGET_OP',
            'deck_edit mutates live PowerPoint presentations only. Use deck_assets(action: "patchDeck") for offline .pptx deck-level patches.',
          )
        }

        const expectedRevNum = parseExpectedLiveRevision(expectedRevision)
        let effectiveExpectedRev = expectedRevNum
        const hasComposeOp = ops.some((raw) => raw.op === 'compose')
        const hasComposeOnExistingSlide = ops.some(
          (raw) => raw.op === 'compose' && (typeof raw.slide === 'number' || typeof raw.slideId === 'string'),
        )

        // P1-02 & P1-E1: Resolve actual target presentation canvas dimensions (and existing slide
        // shapes when composing onto an existing slide) BEFORE compiling compose ops, and CAS-bind
        // the read revision to execution if the caller did not supply expectedRevision.
        let targetPresentationId = target?.presentationId
        let liveCanvas: { slideWidth: number; slideHeight: number } | null = null
        let existingDeckForCompose: Awaited<ReturnType<typeof readLiveDeckModel>>['deck'] | null = null
        if (hasComposeOnExistingSlide) {
          const liveRead = await readLiveDeckModel(options.bridge, targetPresentationId)
          targetPresentationId = liveRead.presentationId
          existingDeckForCompose = liveRead.deck
          if (effectiveExpectedRev === undefined) {
            effectiveExpectedRev = parseExpectedLiveRevision(liveRead.deck.revision)
          }
          if (liveRead.deck.canvasDimensionsResolved !== false) {
            liveCanvas = { slideWidth: liveRead.deck.slideWidth, slideHeight: liveRead.deck.slideHeight }
          } else {
            const dims = await queryLiveCanvasDimensions(options.bridge, targetPresentationId)
            liveCanvas = { slideWidth: dims.slideWidth, slideHeight: dims.slideHeight }
          }
        } else if (hasComposeOp) {
          const dims = await queryLiveCanvasDimensions(options.bridge, targetPresentationId)
          targetPresentationId = dims.presentationId
          liveCanvas = { slideWidth: dims.slideWidth, slideHeight: dims.slideHeight }
        }

        // P1-E1: Maintain projected per-slide UNROTATED geometry + rotationDeg across the ENTIRE plan
        // so setGeometry updates unrotated bounds faithfully and effective rotated AABBs are recomputed
        // whenever validating subsequent compose ops targeting the same slide.
        interface ProjectedShape {
          id?: string
          name: string
          left: number
          top: number
          width: number
          height: number
          rotationDeg: number
          unresolvedReason?: string
        }
        interface ProjectedSlide {
          shapes: ProjectedShape[]
          unverifiableReason?: string
        }
        const projectedSlides = new Map<string, ProjectedSlide>()
        let lastCreatedSlideKey: string | null = null

        const projectedEffectiveRect = (sh: ProjectedShape) => {
          const b = effectiveBounds({
            bounds: { left: sh.left, top: sh.top, width: sh.width, height: sh.height },
            rotationDeg: sh.rotationDeg,
          } as ShapeModel)
          return { name: sh.name, left: b.left, top: b.top, width: b.width, height: b.height }
        }

        if (existingDeckForCompose) {
          for (const s of existingDeckForCompose.slides) {
            const shapes: ProjectedShape[] = s.shapes.map((sh) => {
              const unresolvedReason =
                sh.boundsResolved === false
                  ? `shape "${sh.name}" has unresolved bounds`
                  : sh.rotationResolved === false
                    ? `shape "${sh.name}" has unresolved rotation`
                    : undefined
              return {
                id: sh.id,
                name: sh.name,
                left: sh.bounds.left,
                top: sh.bounds.top,
                width: sh.bounds.width,
                height: sh.bounds.height,
                rotationDeg: sh.rotationDeg ?? 0,
                ...(unresolvedReason ? { unresolvedReason } : {}),
              }
            })
            const firstUnresolved = shapes.find((sh) => sh.unresolvedReason)?.unresolvedReason
            const state: ProjectedSlide = {
              shapes,
              ...(firstUnresolved ? { unverifiableReason: firstUnresolved } : {}),
            }
            projectedSlides.set(`num:${s.slide}`, state)
            projectedSlides.set(`id:${s.id}`, state)
          }
        }

        const getOrCreateProjectedSlide = (ref: { slide?: unknown; slideId?: unknown }): ProjectedSlide | null => {
          if (typeof ref.slide === 'number') {
            const key = `num:${ref.slide}`
            let s = projectedSlides.get(key)
            if (!s) {
              s = { shapes: [] }
              projectedSlides.set(key, s)
            }
            return s
          }
          if (typeof ref.slideId === 'string') {
            const key =
              ref.slideId === '$lastCreated' && lastCreatedSlideKey ? lastCreatedSlideKey : `id:${ref.slideId}`
            let s = projectedSlides.get(key)
            if (!s) {
              s = { shapes: [] }
              projectedSlides.set(key, s)
            }
            return s
          }
          return null
        }

        const expandedOps: BatchOp[] = []
        const opIndexMap: number[] = []
        const constraintsApplied: string[] = []
        const touchedSlides = new Set<number>()
        let lintAllSlides = false

        for (let i = 0; i < ops.length; i++) {
          const raw = ops[i]!
          const opName = typeof raw.op === 'string' ? raw.op : ''
          if (DECK_LEVEL_LIVE_UNSUPPORTED_OPS.has(opName)) {
            return jsonError(
              'UNSUPPORTED_LIVE_OP',
              `Operation "${opName}" is not supported via live Office.js. Use deck_assets(action: "patchDeck") on a local .pptx file instead.`,
              { opIndex: i, op: opName },
            )
          }
          if (opName === 'compose') {
            const { op: _ignored, ...composeArgs } = raw
            const targetProj =
              composeArgs.slide !== undefined || composeArgs.slideId !== undefined
                ? getOrCreateProjectedSlide(composeArgs)
                : null
            if (targetProj?.unverifiableReason) {
              throw new Error(
                `COMPOSE_LAYOUT_UNVERIFIABLE: Cannot safely compose onto target slide because existing geometry cannot be verified (${targetProj.unverifiableReason}).`,
              )
            }
            const existingShapes = targetProj ? targetProj.shapes.map(projectedEffectiveRect) : undefined

            // Enforce actual target canvas dimensions and accumulated existing-shape non-overlap (P1-02, P1-E1)
            const slideRefId = `$created:compose-${i}`
            const composed = composeSlide({
              ...(composeArgs as ComposeSlideInput),
              slideWidth: liveCanvas!.slideWidth,
              slideHeight: liveCanvas!.slideHeight,
              slideRefId,
              ...(existingShapes && existingShapes.length > 0 ? { existingShapes } : {}),
            })

            const composedShapes: ProjectedShape[] = composed.syntheticSlide.shapes.map((sh) => ({
              name: sh.name,
              left: sh.left,
              top: sh.top,
              width: sh.width,
              height: sh.height,
              rotationDeg: 0,
            }))
            if (composed.syntheticSlide.chart) {
              composedShapes.push({
                name: composed.syntheticSlide.chart.name,
                left: composed.syntheticSlide.chart.left,
                top: composed.syntheticSlide.chart.top,
                width: composed.syntheticSlide.chart.width,
                height: composed.syntheticSlide.chart.height,
                rotationDeg: 0,
              })
            }
            if (targetProj) {
              targetProj.shapes.push(...composedShapes)
            } else {
              const createdKey = `id:${slideRefId}`
              projectedSlides.set(createdKey, { shapes: composedShapes })
              lastCreatedSlideKey = createdKey
            }

            for (const cOp of composed.ops) {
              expandedOps.push(cOp)
              opIndexMap.push(i)
            }
            constraintsApplied.push(...composed.constraintsApplied)
            if (typeof composeArgs.slide === 'number') touchedSlides.add(composeArgs.slide)
            else lintAllSlides = true
          } else {
            const validated = BatchOpSchema.parse(raw)
            if (hasComposeOp) {
              if (validated.op === 'addSlide') {
                const key = `id:${validated.refId ?? `$created:op-${i}`}`
                projectedSlides.set(key, { shapes: [] })
                lastCreatedSlideKey = key
              } else if (validated.op === 'duplicateSlide') {
                const src = getOrCreateProjectedSlide(validated)
                const key = `id:${validated.refId ?? `$created:op-${i}`}`
                projectedSlides.set(key, {
                  shapes: src ? src.shapes.map((sh) => ({ ...sh })) : [],
                  ...(src?.unverifiableReason ? { unverifiableReason: src.unverifiableReason } : {}),
                })
                lastCreatedSlideKey = key
              } else if (validated.op === 'addTextBox' || validated.op === 'addShape' || validated.op === 'addTable') {
                const proj = getOrCreateProjectedSlide(validated)
                if (proj) {
                  proj.shapes.push({
                    name: ('name' in validated && validated.name) || validated.op,
                    left: validated.left,
                    top: validated.top,
                    width: validated.width,
                    height: validated.height,
                    rotationDeg: 0,
                  })
                }
              } else if (validated.op === 'insertChart') {
                const proj = getOrCreateProjectedSlide(validated)
                if (proj) {
                  const emu = resolveChartPosition({
                    ...(validated.left !== undefined ? { left: validated.left } : {}),
                    ...(validated.top !== undefined ? { top: validated.top } : {}),
                    ...(validated.width !== undefined ? { width: validated.width } : {}),
                    ...(validated.height !== undefined ? { height: validated.height } : {}),
                  })
                  proj.shapes.push({
                    name: validated.title || 'Chart',
                    left: emu.x / 12700,
                    top: emu.y / 12700,
                    width: emu.cx / 12700,
                    height: emu.cy / 12700,
                    rotationDeg: 0,
                  })
                }
              } else if (validated.op === 'insertImage' || validated.op === 'insertIcon') {
                const proj = getOrCreateProjectedSlide(validated)
                if (proj) {
                  if (
                    validated.left !== undefined &&
                    validated.top !== undefined &&
                    validated.width !== undefined &&
                    validated.height !== undefined
                  ) {
                    proj.shapes.push({
                      name: validated.op,
                      left: validated.left,
                      top: validated.top,
                      width: validated.width,
                      height: validated.height,
                      rotationDeg: 0,
                    })
                  } else {
                    proj.unverifiableReason = `preceding ${validated.op} operation has unspecified placement bounds`
                  }
                }
              } else if (validated.op === 'setGeometry') {
                const proj = getOrCreateProjectedSlide(validated)
                if (proj) {
                  const existing = proj.shapes.find((sh) => sh.id === validated.shapeId)
                  if (existing) {
                    if (validated.left !== undefined) existing.left = validated.left
                    if (validated.top !== undefined) existing.top = validated.top
                    if (validated.width !== undefined) existing.width = validated.width
                    if (validated.height !== undefined) existing.height = validated.height
                  } else if (
                    validated.left !== undefined &&
                    validated.top !== undefined &&
                    validated.width !== undefined &&
                    validated.height !== undefined
                  ) {
                    proj.shapes.push({
                      id: validated.shapeId,
                      name: validated.shapeId,
                      left: validated.left,
                      top: validated.top,
                      width: validated.width,
                      height: validated.height,
                      rotationDeg: 0,
                    })
                  } else {
                    proj.unverifiableReason = `preceding setGeometry on unknown shape "${validated.shapeId}" has partial bounds`
                  }
                }
              } else if (validated.op === 'deleteShapes') {
                const proj = getOrCreateProjectedSlide(validated)
                if (proj) {
                  const delSet = new Set(validated.shapeIds)
                  proj.shapes = proj.shapes.filter((sh) => !sh.id || !delSet.has(sh.id))
                  const remainingUnresolved = proj.shapes.find((sh) => sh.unresolvedReason)?.unresolvedReason
                  if (!remainingUnresolved && proj.unverifiableReason?.startsWith('shape ')) {
                    delete proj.unverifiableReason
                  }
                }
              }
            }
            expandedOps.push(validated)
            opIndexMap.push(i)
            if ('slide' in validated && typeof validated.slide === 'number') {
              touchedSlides.add(validated.slide)
            } else {
              lintAllSlides = true
            }
          }
        }

        const validatedPlan = BatchPlanSchema.parse(expandedOps)
        const outcome = await executeValidatedPlan({
          bridge: options.bridge,
          ops: validatedPlan,
          opIndexMap,
          ...(targetPresentationId ? { presentationId: targetPresentationId } : {}),
          ...(effectiveExpectedRev !== undefined ? { expectedRevision: effectiveExpectedRev } : {}),
        })

        if (outcome.presentationId) {
          await invalidateLiveVerdictsSafely(outcome.presentationId)
        }

        let lintSummary: unknown = null
        if (!skipLint && !outcome.failed && outcome.presentationId) {
          try {
            const fresh = await readLiveDeckModel(options.bridge, outcome.presentationId)
            const resolvedProfile = resolveQualityProfile(profile as Partial<QualityProfile> | undefined)
            const report = lintDeckModel(fresh.deck, resolvedProfile)
            const filteredFindings =
              !lintAllSlides && touchedSlides.size > 0
                ? report.findings.filter((f) => touchedSlides.has(f.slide))
                : report.findings
            lintSummary = {
              passed: filteredFindings.every((f) => f.severity !== 'error'),
              errorCount: filteredFindings.filter((f) => f.severity === 'error').length,
              warningCount: filteredFindings.filter((f) => f.severity === 'warn').length,
              findings: filteredFindings,
            }
          } catch (lintErr) {
            lintSummary = {
              skippedReason: lintErr instanceof Error ? lintErr.message : String(lintErr),
            }
          }
        }

        const isHardTransportError =
          outcome.failed !== null &&
          outcome.completed.length === 0 &&
          (outcome.errorCode === 'COMMAND_OUTCOME_UNKNOWN' ||
            outcome.errorCode === 'COMMAND_NEVER_STARTED' ||
            outcome.errorCode === 'STALE_REVISION')
        const transportDetails =
          outcome.errorCode === 'COMMAND_OUTCOME_UNKNOWN'
            ? { outcome: 'unknown', safeToRetry: false, requiresFreshRead: true }
            : outcome.errorCode === 'COMMAND_NEVER_STARTED'
              ? { outcome: 'never-started', safeToRetry: true, requiresFreshRead: false }
              : outcome.errorCode === 'STALE_REVISION'
                ? { safeToRetry: false, requiresFreshRead: true }
                : undefined

        const payload = {
          ok: !outcome.failed,
          ...(isHardTransportError && outcome.errorCode ? { code: outcome.errorCode } : {}),
          ...(isHardTransportError && outcome.failed && typeof outcome.failed.message === 'string'
            ? { message: outcome.failed.message }
            : {}),
          ...(isHardTransportError && transportDetails ? { details: transportDetails } : {}),
          presentationId: outcome.presentationId,
          revision: `live-r${outcome.revision}`,
          numericRevision: outcome.revision,
          completed: outcome.completed,
          failed: outcome.failed,
          ...(outcome.unknownOutcome.length > 0 ? { unknownOutcome: outcome.unknownOutcome } : {}),
          unattempted: outcome.unattempted,
          ...(outcome.errorCode ? { errorCode: outcome.errorCode } : {}),
          ...(outcome.safeToRetry !== undefined ? { safeToRetry: outcome.safeToRetry } : {}),
          ...(outcome.requiresFreshRead !== undefined ? { requiresFreshRead: outcome.requiresFreshRead } : {}),
          ...(outcome.partiallyCompletedPublicOpIndices.length > 0
            ? { partiallyCompletedPublicOpIndices: outcome.partiallyCompletedPublicOpIndices }
            : {}),
          ...(constraintsApplied.length > 0 ? { constraintsApplied } : {}),
          ...(lintSummary ? { lintSummary } : {}),
        }
        return {
          ...(isHardTransportError ? { isError: true as const } : {}),
          content: [{ type: 'text' as const, text: JSON.stringify(payload) }],
        }
      } catch (err) {
        const e = classifyError(err)
        return jsonError(e.code, e.message, e.details)
      }
    },
  )

  // -------------------------------------------------------------------------
  // 4. deck_exec (mutating, destructiveHint: true)
  // -------------------------------------------------------------------------
  server.registerTool(
    'deck_exec',
    {
      description: 'Compile a `deck` SDK JS script in a bounded worker and execute its validated plan.',
      inputSchema: {
        script: z.string().min(1),
        target: TargetSchema,
        expectedRevision: ExpectedRevisionSchema,
        timeoutMs: z.number().int().min(100).max(MAX_SCRIPT_TIMEOUT_MS).optional(),
        maxCommands: z.number().int().min(1).max(MAX_BATCH_COMMANDS).optional(),
        maxResultBytes: z.number().int().min(1024).max(MAX_SCRIPT_RESULT_BYTES).optional(),
        rawOfficeJs: z.boolean().optional(),
      },
      annotations: { readOnlyHint: false, destructiveHint: true, idempotentHint: false, openWorldHint: false },
    },
    async ({ script, target, expectedRevision, timeoutMs, maxCommands, maxResultBytes, rawOfficeJs }) => {
      try {
        if (target?.filePath) {
          return jsonError('UNSUPPORTED_TARGET_OP', 'deck_exec operates on live PowerPoint presentations only.')
        }
        const expectedRevNum = parseExpectedLiveRevision(expectedRevision)

        if (rawOfficeJs) {
          const allowed = options.allowRawOfficeJs ?? process.env.POWERPOINT_MCP_ALLOW_RAW_OFFICEJS === '1'
          if (!allowed) {
            return jsonError(
              'RAW_OFFICEJS_DISABLED',
              'rawOfficeJs escape hatch is disabled by default. Set POWERPOINT_MCP_ALLOW_RAW_OFFICEJS=1 to enable.',
            )
          }
          const tx = await options.bridge.executeTransaction({
            action: 'executeCode',
            params: { code: script },
            ...(target?.presentationId ? { presentationId: target.presentationId } : {}),
            ...(expectedRevNum !== undefined ? { expectedRevision: expectedRevNum } : {}),
            mutating: true,
            ...(timeoutMs ? { timeoutMs } : {}),
          })
          await invalidateLiveVerdictsSafely(tx.presentationId)
          return jsonOk({
            ok: true,
            mode: 'rawOfficeJs',
            presentationId: tx.presentationId,
            revision: `live-r${tx.revision}`,
            numericRevision: tx.revision,
            data: tx.data,
          })
        }

        // P1-02: Resolve target presentation canvas dimensions BEFORE compiling SDK script
        const dims = await queryLiveCanvasDimensions(options.bridge, target?.presentationId)
        const compiled = await compileDeckSdkScript(script, {
          ...(timeoutMs !== undefined ? { timeoutMs } : {}),
          ...(maxCommands !== undefined ? { maxCommands } : {}),
          ...(maxResultBytes !== undefined ? { maxResultBytes } : {}),
          slideWidth: dims.slideWidth,
          slideHeight: dims.slideHeight,
        })

        if (compiled.ops.length === 0) {
          return jsonOk({
            ok: true,
            mode: 'sdk',
            presentationId: dims.presentationId,
            revision: `live-r${dims.revision}`,
            numericRevision: dims.revision,
            commandCount: 0,
            result: compiled.result,
            completed: [],
            failed: null,
            unattempted: [],
          })
        }

        const outcome = await executeValidatedPlan({
          bridge: options.bridge,
          ops: compiled.ops,
          opIndexMap: compiled.ops.map((_, idx) => idx),
          presentationId: dims.presentationId,
          ...(expectedRevNum !== undefined ? { expectedRevision: expectedRevNum } : {}),
        })

        if (outcome.presentationId) {
          await invalidateLiveVerdictsSafely(outcome.presentationId)
        }

        const isExecHardTransportError =
          outcome.failed !== null &&
          outcome.completed.length === 0 &&
          (outcome.errorCode === 'COMMAND_OUTCOME_UNKNOWN' ||
            outcome.errorCode === 'COMMAND_NEVER_STARTED' ||
            outcome.errorCode === 'STALE_REVISION')
        const execTransportDetails =
          outcome.errorCode === 'COMMAND_OUTCOME_UNKNOWN'
            ? { outcome: 'unknown', safeToRetry: false, requiresFreshRead: true }
            : outcome.errorCode === 'COMMAND_NEVER_STARTED'
              ? { outcome: 'never-started', safeToRetry: true, requiresFreshRead: false }
              : outcome.errorCode === 'STALE_REVISION'
                ? { safeToRetry: false, requiresFreshRead: true }
                : undefined

        const execPayload = {
          ok: !outcome.failed,
          ...(isExecHardTransportError && outcome.errorCode ? { code: outcome.errorCode } : {}),
          ...(isExecHardTransportError && outcome.failed && typeof outcome.failed.message === 'string'
            ? { message: outcome.failed.message }
            : {}),
          ...(isExecHardTransportError && execTransportDetails ? { details: execTransportDetails } : {}),
          mode: 'sdk',
          presentationId: outcome.presentationId,
          revision: `live-r${outcome.revision}`,
          numericRevision: outcome.revision,
          commandCount: compiled.commandCount,
          result: compiled.result,
          completed: outcome.completed,
          failed: outcome.failed,
          ...(outcome.unknownOutcome.length > 0 ? { unknownOutcome: outcome.unknownOutcome } : {}),
          unattempted: outcome.unattempted,
          ...(outcome.errorCode ? { errorCode: outcome.errorCode } : {}),
          ...(outcome.safeToRetry !== undefined ? { safeToRetry: outcome.safeToRetry } : {}),
          ...(outcome.requiresFreshRead !== undefined ? { requiresFreshRead: outcome.requiresFreshRead } : {}),
        }
        return {
          ...(isExecHardTransportError ? { isError: true as const } : {}),
          content: [{ type: 'text' as const, text: JSON.stringify(execPayload) }],
        }
      } catch (err) {
        const e = classifyError(err)
        return jsonError(e.code, e.message, e.details)
      }
    },
  )

  // -------------------------------------------------------------------------
  // 5. deck_render (readOnly)
  // -------------------------------------------------------------------------
  server.registerTool(
    'deck_render',
    {
      description:
        'Render slides to cached PNGs (live or LibreOffice) with optional shape-ID overlays and inline opt-in.',
      inputSchema: {
        target: TargetSchema,
        slides: SlidesSelectSchema,
        width: z.number().int().min(320).max(3840).optional(),
        dpi: z.number().int().min(72).max(300).optional(),
        annotate: z.boolean().optional(),
        inline: z.boolean().optional(),
        exportDir: z.string().min(1).optional(),
        clearCache: z.boolean().optional(),
      },
      annotations: { readOnlyHint: true, idempotentHint: true, openWorldHint: false },
    },
    async ({ target, slides, width, dpi, annotate, inline, exportDir, clearCache }) => {
      try {
        if (clearCache) {
          clearRenderCache(options.renderCacheDir)
        }

        let items: RenderResultItem[]
        let deckRevision: string

        if (target?.filePath) {
          const abs = resolve(target.filePath)
          const deck = await extractDeckModelFromFile(abs)
          const selected = slides !== undefined ? parseSlideSelection(slides, deck.slides.length) : undefined
          items = await renderOfflinePptx(abs, deck, {
            ...(selected ? { slides: selected } : {}),
            ...(dpi !== undefined ? { dpi } : {}),
            ...(annotate !== undefined ? { annotate } : {}),
            ...(inline !== undefined ? { inline } : {}),
            ...(options.renderCacheDir ? { outDir: options.renderCacheDir } : {}),
            ...(exportDir ? { exportDir } : {}),
          })
          deckRevision = deck.revision
        } else {
          const live = await readLiveDeckModel(options.bridge, target?.presentationId)
          const selected = slides !== undefined ? parseSlideSelection(slides, live.deck.slides.length) : undefined
          items = await renderLiveSlides(
            live.deck,
            (slideNum, w) => captureLiveSlidePngBase64(options.bridge, live.presentationId, slideNum, w),
            {
              ...(selected ? { slides: selected } : {}),
              ...(width !== undefined ? { width } : {}),
              ...(annotate !== undefined ? { annotate } : {}),
              ...(inline !== undefined ? { inline } : {}),
              ...(options.renderCacheDir ? { outDir: options.renderCacheDir } : {}),
              ...(exportDir ? { exportDir } : {}),
              getCurrentRevision: async () => `live-r${await options.bridge.getRevision(live.presentationId)}`,
            },
          )
          deckRevision = live.deck.revision
        }

        const content: Array<{ type: 'text'; text: string } | { type: 'image'; data: string; mimeType: string }> = [
          {
            type: 'text',
            text: JSON.stringify({
              ok: true,
              deckRevision,
              count: items.length,
              images: items.map(({ base64: _b64, ...meta }) => meta),
            }),
          },
        ]

        if (inline) {
          for (const item of items) {
            if (item.base64) {
              content.push({ type: 'image', data: item.base64, mimeType: 'image/png' })
            }
          }
        }

        return { content }
      } catch (err) {
        const e = classifyError(err)
        return jsonError(e.code, e.message, e.details)
      }
    },
  )

  // -------------------------------------------------------------------------
  // 6. deck_check (Tier-1 deterministic + daemon-shared Tier-2 cross-family gate)
  // -------------------------------------------------------------------------
  server.registerTool(
    'deck_check',
    {
      description: 'Run Tier-1 lint, issue a visual review bundle, or record a cross-family Tier-2 verdict.',
      inputSchema: {
        mode: z.enum(['check', 'submitVerdict']).default('check'),
        target: TargetSchema,
        slides: SlidesSelectSchema,
        profile: z.record(z.string(), z.unknown()).optional(),
        includeVisualBundle: z.boolean().optional(),
        authorModelFamily: ModelFamilySchema.optional(),
        verdict: z.record(z.string(), z.unknown()).optional(),
      },
      annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false },
    },
    async ({ mode, target, slides, profile, includeVisualBundle, authorModelFamily, verdict }) => {
      try {
        const loaded = await loadDeckFromTarget(options.bridge, target)
        const resolvedProfile = resolveQualityProfile(profile as Partial<QualityProfile> | undefined)
        const tier1 = lintDeckModel(loaded.deck, resolvedProfile)

        if (mode === 'submitVerdict') {
          if (!verdict) {
            return jsonError('MISSING_VERDICT', 'mode="submitVerdict" requires the `verdict` payload.')
          }
          const parsedVerdict = VisualVerdictInputSchema.parse(verdict)
          // P1-09: Record verdict in the shared daemon/bridge authoritative VerdictStore
          const combined = await options.bridge.submitVisualVerdict({
            deckKey: loaded.deckKey,
            currentRevision: loaded.deck.revision,
            tier1Report: tier1,
            input: parsedVerdict,
            passThreshold: resolvedProfile.visualPassThreshold,
          })
          return jsonOk({
            ok: combined.gateStatus === 'PASS',
            ...combined,
          })
        }

        // mode === 'check'
        const selectedNumbers =
          slides !== undefined ? parseSlideSelection(slides, loaded.deck.slides.length) : undefined
        const selectedSet = selectedNumbers ? new Set(selectedNumbers) : null
        const findings = selectedSet ? tier1.findings.filter((f) => selectedSet.has(f.slide)) : tier1.findings
        const errorCount = findings.filter((f) => f.severity === 'error').length
        const warningCount = findings.filter((f) => f.severity === 'warn').length
        const infoCount = findings.filter((f) => f.severity === 'info').length

        // P2-15: Per spec, generate visual bundle by default when Tier-1 has 0 errors,
        // unless caller explicitly opted out with `includeVisualBundle: false`.
        const wantBundle = includeVisualBundle === true || (includeVisualBundle === undefined && errorCount === 0)
        const explicitlyRequested = includeVisualBundle === true

        let visualReviewBundle: unknown = null
        let visualReviewBundleUnavailableReason: string | undefined

        if (wantBundle) {
          try {
            const images = loaded.filePath
              ? await renderOfflinePptx(loaded.filePath, loaded.deck, {
                  ...(selectedNumbers ? { slides: selectedNumbers } : {}),
                  annotate: true,
                  ...(options.renderCacheDir ? { outDir: options.renderCacheDir } : {}),
                })
              : await renderLiveSlides(
                  loaded.deck,
                  (slideNum, w) => captureLiveSlidePngBase64(options.bridge, loaded.presentationId!, slideNum, w),
                  {
                    ...(selectedNumbers ? { slides: selectedNumbers } : {}),
                    annotate: true,
                    ...(options.renderCacheDir ? { outDir: options.renderCacheDir } : {}),
                    getCurrentRevision: async () => `live-r${await options.bridge.getRevision(loaded.presentationId!)}`,
                  },
                )

            const author = authorModelFamily ?? 'other'
            const reviewedSlides =
              selectedNumbers ?? Array.from({ length: loaded.deck.slides.length }, (_, idx) => idx + 1)

            // P1-09, P1-10, P1-B: Issue bundle via shared authoritative store binding author, slides, rubric, pass threshold & profile fingerprint
            const issued = await options.bridge.issueReviewBundle(loaded.deckKey, loaded.deck.revision, {
              authorModelFamily: author,
              reviewedSlides,
              totalSlides: loaded.deck.slides.length,
              rubricIds: DEFAULT_VISUAL_RUBRIC.map((r) => r.id),
              passThreshold: resolvedProfile.visualPassThreshold,
              profileName: resolvedProfile.name,
              profileFingerprint: tier1.profileFingerprint,
            })

            visualReviewBundle = {
              bundleId: issued.bundleId,
              deckRevision: loaded.deck.revision,
              issuedAt: issued.issuedAt,
              authorModelFamily: issued.authorModelFamily,
              recommendedReviewerFamilies: recommendedReviewerFamilies(issued.authorModelFamily),
              coverage: issued.wholeDeck ? 'whole-deck' : 'partial-slides',
              reviewedSlides: issued.reviewedSlides,
              totalSlides: issued.totalSlides,
              passThreshold: issued.passThreshold,
              ...(issued.profileName ? { profileName: issued.profileName } : {}),
              ...(issued.profileFingerprint ? { profileFingerprint: issued.profileFingerprint } : {}),
              rubric: DEFAULT_VISUAL_RUBRIC,
              verdictSchema: VISUAL_VERDICT_JSON_SCHEMA,
              images: images.map(({ base64: _b64, ...meta }) => meta),
            }
          } catch (renderErr) {
            if (explicitlyRequested) throw renderErr
            visualReviewBundleUnavailableReason = renderErr instanceof Error ? renderErr.message : String(renderErr)
          }
        }

        const currentVerdict = await options.bridge.getValidVerdict(loaded.deckKey, loaded.deck.revision)

        return jsonOk({
          ok: errorCount === 0,
          source: loaded.source,
          deckRevision: loaded.deck.revision,
          tier1: {
            passed: errorCount === 0,
            errorCount,
            warningCount,
            infoCount,
            findings,
          },
          currentVerdict,
          ...(visualReviewBundle ? { visualReviewBundle } : {}),
          ...(visualReviewBundleUnavailableReason ? { visualReviewBundleUnavailableReason } : {}),
        })
      } catch (err) {
        const e = classifyError(err)
        return jsonError(e.code, e.message, e.details)
      }
    },
  )

  // -------------------------------------------------------------------------
  // 7. deck_assets (icons, images, brand packs, offline .pptx patchDeck)
  // -------------------------------------------------------------------------
  server.registerTool(
    'deck_assets',
    {
      description:
        'Search icons, inspect images, load/validate/extract brand packs, or safely patch offline .pptx files.',
      inputSchema: {
        action: z.enum(['searchIcons', 'inspectImage', 'loadBrand', 'validateBrand', 'extractBrand', 'patchDeck']),
        query: z.string().optional(),
        limit: z.number().int().min(1).max(50).optional(),
        style: z.enum(['regular', 'filled']).optional(),
        filePath: z.string().optional(),
        brand: z.record(z.string(), z.unknown()).optional(),
        ops: z.array(z.record(z.string(), z.unknown())).optional(),
        outputPath: z.string().optional(),
        inPlace: z.boolean().optional(),
        overwriteExisting: z.boolean().optional(),
      },
      annotations: { readOnlyHint: false, destructiveHint: true, idempotentHint: false, openWorldHint: false },
    },
    async ({ action, query, limit, style, filePath, brand, ops, outputPath, inPlace, overwriteExisting }) => {
      try {
        if (action === 'searchIcons') {
          if (!query || query.trim().length === 0) {
            return jsonError('MISSING_QUERY', 'action="searchIcons" requires a non-empty query string')
          }
          const icons = await searchIcons(query, limit ?? 10, style)
          return jsonOk({ ok: true, query, count: icons.length, icons })
        }

        if (action === 'inspectImage') {
          if (!filePath) {
            return jsonError('MISSING_FILE_PATH', 'action="inspectImage" requires filePath')
          }
          const info = inspectLocalImage(filePath)
          return jsonOk({ ok: true, image: info })
        }

        if (action === 'loadBrand') {
          if (!filePath) {
            return jsonError('MISSING_FILE_PATH', 'action="loadBrand" requires filePath')
          }
          const abs = resolve(filePath)
          if (!existsSync(abs)) {
            return jsonError('FILE_NOT_FOUND', `Brand pack file "${abs}" does not exist`)
          }
          const st = statSync(abs)
          if (st.size > 1024 * 1024) {
            return jsonError('FILE_TOO_LARGE', `Brand pack file "${abs}" exceeds 1 MiB limit`)
          }
          const loaded = BrandPackSchema.parse(JSON.parse(readFileSync(abs, 'utf8')))
          return jsonOk({ ok: true, brand: loaded })
        }

        if (action === 'validateBrand') {
          if (!brand) {
            return jsonError('MISSING_BRAND', 'action="validateBrand" requires a brand object')
          }
          const validated = BrandPackSchema.parse(brand)
          return jsonOk({ ok: true, valid: true, brand: validated })
        }

        if (action === 'extractBrand') {
          if (!filePath) {
            return jsonError('MISSING_FILE_PATH', 'action="extractBrand" requires filePath to a .pptx file')
          }
          const deck = await extractDeckModelFromFile(resolve(filePath))
          const extracted = extractBrandPackFromDeck(deck)
          return jsonOk({ ok: true, brand: extracted })
        }

        // action === 'patchDeck'
        if (!filePath) {
          return jsonError(
            'UNSUPPORTED_LIVE_OP',
            'patchDeck requires a local .pptx `filePath` (deck-level patching is offline-only to avoid live Office.js split-brain).',
          )
        }
        if (!ops || ops.length === 0) {
          return jsonError('MISSING_OPS', 'action="patchDeck" requires a non-empty ops array')
        }
        const parsedOps = z.array(DeckPatchOpSchema).min(1).parse(ops)

        // P1-12: Fail closed when live-presentation discovery fails instead of swallowing errors.
        let activeLiveFilePaths: string[]
        try {
          const livePresentations = await options.bridge.listPresentations()
          activeLiveFilePaths = livePresentations
            .map((p) => p.filePath)
            .filter((p): p is string => typeof p === 'string' && p.length > 0)
        } catch (discoveryErr) {
          const msg = discoveryErr instanceof Error ? discoveryErr.message : String(discoveryErr)
          const daemonAbsent = msg.includes('SOCKET_NOT_FOUND') || msg.includes('RUNTIME_DIR_MISSING')
          const mayConflictWithOpenFile = inPlace === true || overwriteExisting === true
          if (!daemonAbsent || mayConflictWithOpenFile) {
            return jsonError(
              'LIVE_DISCOVERY_FAILED',
              `Refusing to patch "${filePath}" because live presentation discovery failed (${msg}). Verify the bridge daemon or write to a new non-conflicting outputPath.`,
              { daemonAbsent, inPlace: Boolean(inPlace), overwriteExisting: Boolean(overwriteExisting) },
            )
          }
          activeLiveFilePaths = []
        }

        const result = await patchPptxDeck({
          filePath,
          ops: parsedOps,
          ...(outputPath ? { outputPath } : {}),
          ...(inPlace !== undefined ? { inPlace } : {}),
          ...(overwriteExisting !== undefined ? { overwriteExisting } : {}),
          activeLiveFilePaths,
        })

        // Invalidate any recorded visual verdicts for the patched output path in shared store
        await options.bridge.invalidateVerdicts(`file:${result.outputPath}`)
        localVerdictStore.invalidate(`file:${result.outputPath}`)

        return jsonOk({ ok: true, ...result })
      } catch (err) {
        const e = classifyError(err)
        return jsonError(e.code, e.message, e.details)
      }
    },
  )

  return { verdictStore: localVerdictStore }
}
