import { existsSync, readFileSync, statSync } from 'node:fs'
import { resolve } from 'node:path'
import type { McpServer } from '@modelcontextprotocol/sdk/server/mcp.js'
import JSZip from 'jszip'
import { z } from 'zod'
import { searchIcons } from '../icons.ts'
import { type ComposeSlideInput, composeSlide } from './compose.ts'
import { type BridgeClient, diagnoseBridgeStatus } from './daemon.ts'
import {
  captureLiveSlidePngBase64,
  loadDeckFromTarget,
  parseSlideSelection,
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
  lintDeckModel,
  ModelFamilySchema,
  recommendedReviewerFamilies,
  VerdictStore,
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
  MAX_SCRIPT_TIMEOUT_MS,
} from './sdk.ts'

// ---------------------------------------------------------------------------
// PowerPoint MCP v2 — 7 Orthogonal Tools
//   1. deck_status  (readOnly)
//   2. deck_read    (readOnly)
//   3. deck_edit    (mutating)
//   4. deck_exec    (mutating)
//   5. deck_render  (readOnly)
//   6. deck_check   (tiered quality gate + closed-loop cross-family verdict)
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

function classifyError(err: unknown): { code: string; message: string } {
  const msg = err instanceof Error ? err.message : String(err)
  const prefixMatch = /^([A-Z][A-Z0-9_]{2,}):\s*(.*)$/.exec(msg)
  if (prefixMatch) {
    return { code: prefixMatch[1]!, message: prefixMatch[2] || msg }
  }
  return { code: 'TOOL_ERROR', message: msg }
}

const MAX_XML_PART_FILE_BYTES = 100 * 1024 * 1024 // 100 MiB zip ceiling

async function readOoxmlPartFromFile(filePath: string, partPath: string): Promise<string> {
  if (!partPath || partPath.startsWith('/') || partPath.includes('..') || partPath.includes('\\')) {
    throw new Error(`INVALID_PART_PATH: Part path "${partPath}" must be a relative OOXML entry without traversal`)
  }
  const abs = resolve(filePath)
  if (!existsSync(abs)) {
    throw new Error(`FILE_NOT_FOUND: "${abs}" does not exist`)
  }
  const st = statSync(abs)
  if (st.size > MAX_XML_PART_FILE_BYTES) {
    throw new Error(`FILE_TOO_LARGE: "${abs}" (${st.size} bytes) exceeds ${MAX_XML_PART_FILE_BYTES}-byte limit`)
  }
  const zip = await JSZip.loadAsync(readFileSync(abs))
  await validateZipLimits(zip)
  const entry = zip.file(partPath)
  if (!entry) {
    throw new Error(`PART_NOT_FOUND: OOXML part "${partPath}" does not exist in "${abs}"`)
  }
  return entry.async('string')
}

export function registerV2Tools(server: McpServer, options: RegisterV2ToolsOptions): { verdictStore: VerdictStore } {
  const verdictStore = options.verdictStore ?? new VerdictStore()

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
        return jsonError(e.code, e.message)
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
        partPath: z.string().optional(),
      },
      annotations: { readOnlyHint: true, idempotentHint: true, openWorldHint: false },
    },
    async ({ view, target, slides, fields, query, partPath }) => {
      try {
        if (view === 'sdk') {
          const validSlices = new Set(['all', 'slide', 'layout', 'shapes', 'tables'])
          const slice =
            query && validSlices.has(query) ? (query as 'all' | 'slide' | 'layout' | 'shapes' | 'tables') : 'all'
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
          const presentations = await options.bridge.listPresentations().catch(() => [])
          const matched = target?.presentationId
            ? presentations.find((p) => p.presentationId === target.presentationId)
            : presentations[0]
          if (matched?.filePath && existsSync(matched.filePath)) {
            const xml = await readOoxmlPartFromFile(matched.filePath, partPath)
            return jsonOk({
              source: 'live-file-backed',
              presentationId: matched.presentationId,
              filePath: matched.filePath,
              partPath,
              xml,
            })
          }
          return jsonError(
            'UNSUPPORTED_TARGET_OP',
            'view="xml" requires target.filePath or a saved file-backed live presentation.',
          )
        }

        const loaded = await loadDeckFromTarget(options.bridge, target)
        const { deck } = loaded

        if (view === 'summary') {
          return jsonOk({
            source: deck.source,
            ...(loaded.presentationId ? { presentationId: loaded.presentationId } : {}),
            ...(deck.filePath ? { filePath: deck.filePath } : {}),
            revision: deck.revision,
            slideWidth: deck.slideWidth,
            slideHeight: deck.slideHeight,
            slideCount: deck.slides.length,
            theme: {
              fonts: deck.theme.fonts,
              colors: deck.theme.colors,
            },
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
              }
            }),
          })
        }

        if (view === 'layouts') {
          return jsonOk({
            source: deck.source,
            revision: deck.revision,
            layouts: deck.layouts,
          })
        }

        if (view === 'theme') {
          return jsonOk({
            source: deck.source,
            revision: deck.revision,
            theme: deck.theme,
            themes: deck.themes,
          })
        }

        const selectedNumbers = parseSlideSelection(slides, deck.slides.length)
        const selectedSet = new Set(selectedNumbers)
        const selectedSlides = deck.slides.filter((s) => selectedSet.has(s.slide))

        if (view === 'notes') {
          return jsonOk({
            source: deck.source,
            revision: deck.revision,
            notes: selectedSlides.map((s) => ({
              slide: s.slide,
              id: s.id,
              notes: s.notes ?? '',
            })),
          })
        }

        if (view === 'search') {
          if (!query || query.trim().length === 0) {
            return jsonError('MISSING_QUERY', 'view="search" requires a non-empty query string')
          }
          const needle = query.toLowerCase()
          const matches: Array<{
            slide: number
            location: 'shape' | 'notes' | 'table'
            shapeId?: string
            shapeName?: string
            snippet: string
          }> = []
          for (const s of selectedSlides) {
            if (s.notes?.toLowerCase().includes(needle)) {
              matches.push({ slide: s.slide, location: 'notes', snippet: s.notes.slice(0, 200) })
            }
            for (const sh of s.shapes) {
              if (sh.text?.fullText.toLowerCase().includes(needle)) {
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
                if (flat.toLowerCase().includes(needle)) {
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
          ...(loaded.presentationId ? { presentationId: loaded.presentationId } : {}),
          revision: deck.revision,
          slideWidth: deck.slideWidth,
          slideHeight: deck.slideHeight,
          slides: projectedSlides,
        })
      } catch (err) {
        const e = classifyError(err)
        return jsonError(e.code, e.message)
      }
    },
  )

  // -------------------------------------------------------------------------
  // 3. deck_edit (mutating)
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
      annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false },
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
        const expandedOps: BatchOp[] = []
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
            const composed = composeSlide(composeArgs as ComposeSlideInput)
            expandedOps.push(...composed.ops)
            constraintsApplied.push(...composed.constraintsApplied)
            if (typeof composeArgs.slide === 'number') touchedSlides.add(composeArgs.slide)
            else lintAllSlides = true
          } else {
            const validated = BatchOpSchema.parse(raw)
            expandedOps.push(validated)
            if ('slide' in validated && typeof validated.slide === 'number') {
              touchedSlides.add(validated.slide)
            } else {
              lintAllSlides = true
            }
          }
        }

        const validatedPlan = BatchPlanSchema.parse(expandedOps)
        const tx = await options.bridge.executeTransaction({
          action: 'executeBatch',
          params: { ops: validatedPlan },
          ...(target?.presentationId ? { presentationId: target.presentationId } : {}),
          ...(expectedRevNum !== undefined ? { expectedRevision: expectedRevNum } : {}),
          mutating: true,
        })

        // Any live mutation invalidates prior visual review verdicts for this deck
        verdictStore.invalidate(`live:${tx.presentationId}`)

        const batchData = (tx.data ?? {}) as {
          completed?: unknown[]
          failed?: unknown | null
          unattempted?: number[]
        }

        let lintSummary: unknown = null
        if (!skipLint) {
          try {
            const fresh = await readLiveDeckModel(options.bridge, tx.presentationId)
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

        return jsonOk({
          ok: !batchData.failed,
          presentationId: tx.presentationId,
          revision: `live-r${tx.revision}`,
          numericRevision: tx.revision,
          completed: batchData.completed ?? [],
          failed: batchData.failed ?? null,
          unattempted: batchData.unattempted ?? [],
          ...(constraintsApplied.length > 0 ? { constraintsApplied } : {}),
          ...(lintSummary ? { lintSummary } : {}),
        })
      } catch (err) {
        const e = classifyError(err)
        return jsonError(e.code, e.message)
      }
    },
  )

  // -------------------------------------------------------------------------
  // 4. deck_exec (mutating)
  // -------------------------------------------------------------------------
  server.registerTool(
    'deck_exec',
    {
      description: 'Compile a `deck` SDK JS script into a validated batch plan and execute in 1 PowerPoint round-trip.',
      inputSchema: {
        script: z.string().min(1),
        target: TargetSchema,
        expectedRevision: ExpectedRevisionSchema,
        timeoutMs: z.number().int().min(100).max(MAX_SCRIPT_TIMEOUT_MS).optional(),
        maxCommands: z.number().int().min(1).max(MAX_BATCH_COMMANDS).optional(),
        rawOfficeJs: z.boolean().optional(),
      },
      annotations: { readOnlyHint: false, destructiveHint: true, idempotentHint: false, openWorldHint: false },
    },
    async ({ script, target, expectedRevision, timeoutMs, maxCommands, rawOfficeJs }) => {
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
          verdictStore.invalidate(`live:${tx.presentationId}`)
          return jsonOk({
            ok: true,
            mode: 'rawOfficeJs',
            presentationId: tx.presentationId,
            revision: `live-r${tx.revision}`,
            numericRevision: tx.revision,
            data: tx.data,
          })
        }

        const compiled = compileDeckSdkScript(script, {
          ...(timeoutMs !== undefined ? { timeoutMs } : {}),
          ...(maxCommands !== undefined ? { maxCommands } : {}),
        })

        if (compiled.ops.length === 0) {
          return jsonOk({
            ok: true,
            mode: 'sdk',
            commandCount: 0,
            result: compiled.result,
            completed: [],
            failed: null,
            unattempted: [],
          })
        }

        const tx = await options.bridge.executeTransaction({
          action: 'executeBatch',
          params: { ops: compiled.ops },
          ...(target?.presentationId ? { presentationId: target.presentationId } : {}),
          ...(expectedRevNum !== undefined ? { expectedRevision: expectedRevNum } : {}),
          mutating: true,
        })

        verdictStore.invalidate(`live:${tx.presentationId}`)

        const batchData = (tx.data ?? {}) as {
          completed?: unknown[]
          failed?: unknown | null
          unattempted?: number[]
        }

        return jsonOk({
          ok: !batchData.failed,
          mode: 'sdk',
          presentationId: tx.presentationId,
          revision: `live-r${tx.revision}`,
          numericRevision: tx.revision,
          commandCount: compiled.commandCount,
          result: compiled.result,
          completed: batchData.completed ?? [],
          failed: batchData.failed ?? null,
          unattempted: batchData.unattempted ?? [],
        })
      } catch (err) {
        const e = classifyError(err)
        return jsonError(e.code, e.message)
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
        return jsonError(e.code, e.message)
      }
    },
  )

  // -------------------------------------------------------------------------
  // 6. deck_check (Tier-1 deterministic + Tier-2 closed-loop cross-family gate)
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
          const combined = verdictStore.evaluateAndRecord(
            loaded.deckKey,
            loaded.deck.revision,
            tier1,
            parsedVerdict,
            resolvedProfile.visualPassThreshold,
          )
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

        let visualReviewBundle: unknown = null
        if (includeVisualBundle) {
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

          const issued = verdictStore.issueReviewBundle(loaded.deckKey, loaded.deck.revision)
          const author = authorModelFamily ?? 'other'
          visualReviewBundle = {
            bundleId: issued.bundleId,
            deckRevision: loaded.deck.revision,
            issuedAt: issued.issuedAt,
            authorModelFamily: author,
            recommendedReviewerFamilies: recommendedReviewerFamilies(author),
            passThreshold: resolvedProfile.visualPassThreshold,
            rubric: DEFAULT_VISUAL_RUBRIC,
            images: images.map(({ base64: _b64, ...meta }) => meta),
          }
        }

        const currentVerdict = verdictStore.getValidVerdict(loaded.deckKey, loaded.deck.revision)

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
        })
      } catch (err) {
        const e = classifyError(err)
        return jsonError(e.code, e.message)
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
      annotations: { readOnlyHint: false, destructiveHint: false, idempotentHint: false, openWorldHint: false },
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
        const livePresentations = await options.bridge.listPresentations().catch(() => [])
        const activeLiveFilePaths = livePresentations
          .map((p) => p.filePath)
          .filter((p): p is string => typeof p === 'string' && p.length > 0)

        const result = await patchPptxDeck({
          filePath,
          ops: parsedOps,
          ...(outputPath ? { outputPath } : {}),
          ...(inPlace !== undefined ? { inPlace } : {}),
          ...(overwriteExisting !== undefined ? { overwriteExisting } : {}),
          activeLiveFilePaths,
        })

        // Invalidate any recorded visual verdicts for the patched output path
        verdictStore.invalidate(`file:${result.outputPath}`)

        return jsonOk({ ok: true, ...result })
      } catch (err) {
        const e = classifyError(err)
        return jsonError(e.code, e.message)
      }
    },
  )

  return { verdictStore }
}
