import vm from 'node:vm'
import { z } from 'zod'
import { HexColorSchema, normalizeHex } from './deck-model.ts'

// ---------------------------------------------------------------------------
// Strict Zod schema for validated `executeBatch` command plans
// Matches addin/app.js trusted `pp` batch interpreter 1:1.
// ---------------------------------------------------------------------------

function requireHex(raw: string): string {
  const hex = normalizeHex(raw)
  if (!hex) throw new Error(`INVALID_HEX: "${raw}"`)
  return hex
}

export const FontSpecSchema = z
  .object({
    size: z.number().min(6).max(200).optional(),
    bold: z.boolean().optional(),
    italic: z.boolean().optional(),
    color: HexColorSchema.transform(requireHex).optional(),
    name: z.string().min(1).max(100).optional(),
  })
  .strict()
export type FontSpec = z.infer<typeof FontSpecSchema>

const SlideRefFields = {
  slide: z.number().int().min(1).optional(),
  slideId: z.string().min(1).optional(),
}

function hasSlideRef(v: { slide?: number | undefined; slideId?: string | undefined }): boolean {
  return v.slide !== undefined || v.slideId !== undefined
}

const SLIDE_REF_MSG = 'Operation must specify either 1-based `slide` or `slideId`'

export const AddSlideOpSchema = z
  .object({
    op: z.literal('addSlide'),
    layoutId: z.string().min(1).optional(),
    slideMasterId: z.string().min(1).optional(),
    position: z.number().int().min(1).optional(),
  })
  .strict()

export const DeleteSlideOpSchema = z
  .object({
    op: z.literal('deleteSlide'),
    ...SlideRefFields,
  })
  .strict()
  .refine(hasSlideRef, SLIDE_REF_MSG)

export const ReorderSlideOpSchema = z
  .object({
    op: z.literal('reorderSlide'),
    ...SlideRefFields,
    toPosition: z.number().int().min(1),
  })
  .strict()
  .refine(hasSlideRef, SLIDE_REF_MSG)

export const AddTextBoxOpSchema = z
  .object({
    op: z.literal('addTextBox'),
    ...SlideRefFields,
    text: z.string(),
    left: z.number().finite(),
    top: z.number().finite(),
    width: z.number().positive().finite(),
    height: z.number().positive().finite(),
    name: z.string().min(1).max(120).optional(),
    fill: HexColorSchema.transform(requireHex).optional(),
    lineVisible: z.boolean().optional(),
    lineColor: HexColorSchema.transform(requireHex).optional(),
    lineWeight: z.number().min(0).max(50).optional(),
    font: FontSpecSchema.optional(),
  })
  .strict()
  .refine(hasSlideRef, SLIDE_REF_MSG)

export const AddShapeOpSchema = z
  .object({
    op: z.literal('addShape'),
    ...SlideRefFields,
    geometry: z.string().min(1).max(60).default('Rectangle'),
    text: z.string().optional(),
    left: z.number().finite(),
    top: z.number().finite(),
    width: z.number().positive().finite(),
    height: z.number().positive().finite(),
    name: z.string().min(1).max(120).optional(),
    fill: HexColorSchema.transform(requireHex).optional(),
    lineVisible: z.boolean().optional(),
    lineColor: HexColorSchema.transform(requireHex).optional(),
    lineWeight: z.number().min(0).max(50).optional(),
    font: FontSpecSchema.optional(),
  })
  .strict()
  .refine(hasSlideRef, SLIDE_REF_MSG)

export const AddTableOpSchema = z
  .object({
    op: z.literal('addTable'),
    ...SlideRefFields,
    rows: z.number().int().min(1).max(50),
    cols: z.number().int().min(1).max(25),
    left: z.number().finite(),
    top: z.number().finite(),
    width: z.number().positive().finite(),
    height: z.number().positive().finite(),
    values: z.array(z.array(z.string())).optional(),
  })
  .strict()
  .refine(hasSlideRef, SLIDE_REF_MSG)

export const SetTextOpSchema = z
  .object({
    op: z.literal('setText'),
    ...SlideRefFields,
    shapeId: z.string().min(1),
    text: z.string(),
    font: FontSpecSchema.optional(),
  })
  .strict()
  .refine(hasSlideRef, SLIDE_REF_MSG)

export const SetStyleOpSchema = z
  .object({
    op: z.literal('setStyle'),
    ...SlideRefFields,
    shapeId: z.string().min(1),
    fill: HexColorSchema.transform(requireHex).optional(),
    lineVisible: z.boolean().optional(),
    lineColor: HexColorSchema.transform(requireHex).optional(),
    lineWeight: z.number().min(0).max(50).optional(),
    font: FontSpecSchema.optional(),
  })
  .strict()
  .refine(hasSlideRef, SLIDE_REF_MSG)

export const SetGeometryOpSchema = z
  .object({
    op: z.literal('setGeometry'),
    ...SlideRefFields,
    shapeId: z.string().min(1),
    left: z.number().finite().optional(),
    top: z.number().finite().optional(),
    width: z.number().positive().finite().optional(),
    height: z.number().positive().finite().optional(),
  })
  .strict()
  .refine(hasSlideRef, SLIDE_REF_MSG)

export const DeleteShapesOpSchema = z
  .object({
    op: z.literal('deleteShapes'),
    ...SlideRefFields,
    shapeIds: z.array(z.string().min(1)).min(1),
  })
  .strict()
  .refine(hasSlideRef, SLIDE_REF_MSG)

export const SetBackgroundOpSchema = z
  .object({
    op: z.literal('setBackground'),
    ...SlideRefFields,
    color: HexColorSchema.transform(requireHex),
  })
  .strict()
  .refine(hasSlideRef, SLIDE_REF_MSG)

export const BatchOpSchema = z.union([
  AddSlideOpSchema,
  DeleteSlideOpSchema,
  ReorderSlideOpSchema,
  AddTextBoxOpSchema,
  AddShapeOpSchema,
  AddTableOpSchema,
  SetTextOpSchema,
  SetStyleOpSchema,
  SetGeometryOpSchema,
  DeleteShapesOpSchema,
  SetBackgroundOpSchema,
])
export type BatchOp = z.infer<typeof BatchOpSchema>
export type BatchOpInput = z.input<typeof BatchOpSchema>

export const MAX_BATCH_COMMANDS = 200
export const MAX_SCRIPT_TIMEOUT_MS = 30_000
export const MAX_SCRIPT_RESULT_BYTES = 262_144

export const BatchPlanSchema = z.array(BatchOpSchema).max(MAX_BATCH_COMMANDS)

// ---------------------------------------------------------------------------
// Layout geometry helpers exposed in `deck` SDK & reused by compose engine
// ---------------------------------------------------------------------------

export interface RectBounds {
  left: number
  top: number
  width: number
  height: number
}

export function layoutGrid(opts: {
  left: number
  top: number
  width: number
  height: number
  cols: number
  rows: number
  gapX?: number
  gapY?: number
}): RectBounds[] {
  const cols = Math.max(1, Math.floor(opts.cols))
  const rows = Math.max(1, Math.floor(opts.rows))
  const gapX = opts.gapX ?? 16
  const gapY = opts.gapY ?? 16
  const cellW = (opts.width - gapX * (cols - 1)) / cols
  const cellH = (opts.height - gapY * (rows - 1)) / rows
  if (cellW <= 0 || cellH <= 0) {
    throw new Error(`INVALID_GRID: cell dimensions (${cellW.toFixed(1)}x${cellH.toFixed(1)}) must be positive`)
  }
  const rects: RectBounds[] = []
  for (let r = 0; r < rows; r++) {
    for (let c = 0; c < cols; c++) {
      rects.push({
        left: Math.round((opts.left + c * (cellW + gapX)) * 100) / 100,
        top: Math.round((opts.top + r * (cellH + gapY)) * 100) / 100,
        width: Math.round(cellW * 100) / 100,
        height: Math.round(cellH * 100) / 100,
      })
    }
  }
  return rects
}

export function layoutSplit(opts: {
  left: number
  top: number
  width: number
  height: number
  ratios: number[]
  direction?: 'horizontal' | 'vertical'
  gap?: number
}): RectBounds[] {
  if (!Array.isArray(opts.ratios) || opts.ratios.length === 0) {
    throw new Error('INVALID_SPLIT: ratios must be a non-empty array of positive numbers')
  }
  const sum = opts.ratios.reduce((acc, r) => acc + r, 0)
  if (!Number.isFinite(sum) || sum <= 0 || opts.ratios.some((r) => !Number.isFinite(r) || r <= 0)) {
    throw new Error('INVALID_SPLIT: all ratios must be positive finite numbers')
  }
  const dir = opts.direction ?? 'horizontal'
  const gap = opts.gap ?? 18
  const totalGap = gap * (opts.ratios.length - 1)
  const usable = (dir === 'horizontal' ? opts.width : opts.height) - totalGap
  if (usable <= 0) {
    throw new Error('INVALID_SPLIT: usable span after gaps must be positive')
  }
  const out: RectBounds[] = []
  let cursor = dir === 'horizontal' ? opts.left : opts.top
  for (const r of opts.ratios) {
    const span = (usable * r) / sum
    if (dir === 'horizontal') {
      out.push({
        left: Math.round(cursor * 100) / 100,
        top: opts.top,
        width: Math.round(span * 100) / 100,
        height: opts.height,
      })
    } else {
      out.push({
        left: opts.left,
        top: Math.round(cursor * 100) / 100,
        width: opts.width,
        height: Math.round(span * 100) / 100,
      })
    }
    cursor += span + gap
  }
  return out
}

// ---------------------------------------------------------------------------
// Bounded `deck` SDK plan compiler (trusted harness-authored scripts)
// NOTE: `node:vm` provides resource bounds (timeout, command cap, no ambient
// process/fs/require globals) for trusted harness scripts; it is NOT an
// untrusted-code security sandbox. Every emitted op is Zod-validated before
// any command reaches the PowerPoint add-in.
// ---------------------------------------------------------------------------

export interface CompileSdkOptions {
  timeoutMs?: number
  maxCommands?: number
  maxResultBytes?: number
  slideWidth?: number
  slideHeight?: number
}

export interface CompiledSdkPlan {
  ops: BatchOp[]
  result: unknown
  commandCount: number
}

export function compileDeckSdkScript(script: string, options: CompileSdkOptions = {}): CompiledSdkPlan {
  if (typeof script !== 'string' || script.trim().length === 0) {
    throw new Error('INVALID_SCRIPT: script must be a non-empty string')
  }
  const timeoutMs = Math.min(Math.max(100, options.timeoutMs ?? 5_000), MAX_SCRIPT_TIMEOUT_MS)
  const maxCommands = Math.min(Math.max(1, options.maxCommands ?? MAX_BATCH_COMMANDS), MAX_BATCH_COMMANDS)
  const maxResultBytes = Math.min(
    Math.max(1024, options.maxResultBytes ?? MAX_SCRIPT_RESULT_BYTES),
    MAX_SCRIPT_RESULT_BYTES,
  )
  const slideWidth = options.slideWidth ?? 960
  const slideHeight = options.slideHeight ?? 540

  const rawOps: unknown[] = []
  const pushOp = (op: Record<string, unknown>) => {
    if (rawOps.length >= maxCommands) {
      throw new Error(`MAX_COMMANDS_EXCEEDED: Script exceeded limit of ${maxCommands} batch operations`)
    }
    rawOps.push(op)
  }

  const makeSlideBuilder = (ref: { slide?: number; slideId?: string }) => {
    const builder = {
      setBackground(color: string) {
        pushOp({ op: 'setBackground', ...ref, color })
        return builder
      },
      addText(
        text: string,
        opts: {
          left: number
          top: number
          width: number
          height: number
          name?: string
          fill?: string
          lineVisible?: boolean
          lineColor?: string
          lineWeight?: number
          font?: FontSpec
        },
      ) {
        pushOp({ op: 'addTextBox', ...ref, text, ...opts })
        return builder
      },
      addShape(
        geometry: string,
        opts: {
          left: number
          top: number
          width: number
          height: number
          text?: string
          name?: string
          fill?: string
          lineVisible?: boolean
          lineColor?: string
          lineWeight?: number
          font?: FontSpec
        },
      ) {
        pushOp({ op: 'addShape', ...ref, geometry, ...opts })
        return builder
      },
      addCard(opts: {
        left: number
        top: number
        width: number
        height: number
        title: string
        body: string
        fill?: string
        borderColor?: string
        titleColor?: string
        bodyColor?: string
        fontName?: string
        name?: string
      }) {
        const pad = 16
        const titleH = Math.min(34, Math.max(24, Math.round(opts.height * 0.24)))
        const bodyTop = opts.top + pad + titleH + 6
        const bodyH = Math.max(28, opts.height - pad * 2 - titleH - 6)
        const baseName = opts.name ?? 'Card'
        pushOp({
          op: 'addShape',
          ...ref,
          geometry: 'RoundRectangle',
          left: opts.left,
          top: opts.top,
          width: opts.width,
          height: opts.height,
          name: baseName,
          fill: opts.fill ?? '#F8FAFC',
          lineVisible: true,
          lineColor: opts.borderColor ?? '#CBD5E1',
          lineWeight: 1,
        })
        pushOp({
          op: 'addTextBox',
          ...ref,
          text: opts.title,
          left: opts.left + pad,
          top: opts.top + pad,
          width: Math.max(20, opts.width - pad * 2),
          height: titleH,
          name: `${baseName} Title`,
          font: {
            size: 16,
            bold: true,
            color: opts.titleColor ?? '#0F172A',
            ...(opts.fontName ? { name: opts.fontName } : {}),
          },
        })
        pushOp({
          op: 'addTextBox',
          ...ref,
          text: opts.body,
          left: opts.left + pad,
          top: bodyTop,
          width: Math.max(20, opts.width - pad * 2),
          height: bodyH,
          name: `${baseName} Body`,
          font: {
            size: 14,
            color: opts.bodyColor ?? '#334155',
            ...(opts.fontName ? { name: opts.fontName } : {}),
          },
        })
        return builder
      },
      addTable(
        rows: number,
        cols: number,
        opts: { left: number; top: number; width: number; height: number; values?: string[][] },
      ) {
        pushOp({ op: 'addTable', ...ref, rows, cols, ...opts })
        return builder
      },
      setText(shapeId: string, text: string, font?: FontSpec) {
        pushOp({ op: 'setText', ...ref, shapeId, text, ...(font ? { font } : {}) })
        return builder
      },
      setStyle(
        shapeId: string,
        opts: { fill?: string; lineVisible?: boolean; lineColor?: string; lineWeight?: number; font?: FontSpec },
      ) {
        pushOp({ op: 'setStyle', ...ref, shapeId, ...opts })
        return builder
      },
      setGeometry(shapeId: string, opts: { left?: number; top?: number; width?: number; height?: number }) {
        pushOp({ op: 'setGeometry', ...ref, shapeId, ...opts })
        return builder
      },
      deleteShapes(shapeIds: string[]) {
        pushOp({ op: 'deleteShapes', ...ref, shapeIds })
        return builder
      },
    }
    return Object.freeze(builder)
  }

  const deckApi = Object.freeze({
    slideWidth,
    slideHeight,
    slide(ref: number | string) {
      if (typeof ref === 'number') {
        if (!Number.isInteger(ref) || ref < 1) {
          throw new Error(`INVALID_SLIDE_REF: Slide number must be a 1-based integer (got ${ref})`)
        }
        return makeSlideBuilder({ slide: ref })
      }
      if (typeof ref === 'string' && ref.length > 0) {
        return makeSlideBuilder({ slideId: ref })
      }
      throw new Error('INVALID_SLIDE_REF: Expected 1-based slide number or non-empty slideId')
    },
    addSlide(opts?: { layoutId?: string; slideMasterId?: string; position?: number }) {
      pushOp({ op: 'addSlide', ...(opts ?? {}) })
      return makeSlideBuilder({ slideId: '$lastCreated' })
    },
    deleteSlide(ref: number | string) {
      if (typeof ref === 'number') pushOp({ op: 'deleteSlide', slide: ref })
      else pushOp({ op: 'deleteSlide', slideId: ref })
    },
    reorderSlide(ref: number | string, toPosition: number) {
      if (typeof ref === 'number') pushOp({ op: 'reorderSlide', slide: ref, toPosition })
      else pushOp({ op: 'reorderSlide', slideId: ref, toPosition })
    },
    layoutGrid,
    layoutSplit,
  })

  // Create clean null-prototype context with no ambient process/fs/require globals
  const sandbox = Object.assign(Object.create(null) as Record<string, unknown>, {
    deck: deckApi,
    Math,
    JSON,
    Number,
    String,
    Boolean,
    Array,
    Object,
  })
  const context = vm.createContext(sandbox, {
    codeGeneration: { strings: false, wasm: false },
  })

  const wrapped = `(function(deck){\n${script}\n})(deck)`
  const compiled = new vm.Script(wrapped, { filename: 'deck-exec-plan.js' })
  const rawResult = compiled.runInContext(context, { timeout: timeoutMs })

  // Validate entire emitted plan against strict BatchPlanSchema BEFORE touching PowerPoint
  const validatedOps = BatchPlanSchema.parse(rawOps)

  let serializedResult: unknown = null
  if (rawResult !== undefined) {
    const jsonText = JSON.stringify(rawResult)
    if (jsonText !== undefined) {
      if (Buffer.byteLength(jsonText, 'utf8') > maxResultBytes) {
        throw new Error(`RESULT_TOO_LARGE: Script return value exceeds ${maxResultBytes} bytes`)
      }
      serializedResult = JSON.parse(jsonText) as unknown
    }
  }

  return {
    ops: validatedOps,
    result: serializedResult,
    commandCount: validatedOps.length,
  }
}

// ---------------------------------------------------------------------------
// Compact `.d.ts` reference slices for `deck_read(view: "sdk")`
// ---------------------------------------------------------------------------

export type SdkQuerySlice = 'all' | 'slide' | 'layout' | 'shapes' | 'tables'

const SDK_SLICES: Record<Exclude<SdkQuerySlice, 'all'>, string> = {
  slide: `// Slide navigation & creation (1-based slide numbers)
interface DeckSDK {
  readonly slideWidth: number;  // default 960pt (13.33")
  readonly slideHeight: number; // default 540pt (7.5")
  slide(n: number | string): SlideBuilder; // 1-based number or slideId
  addSlide(opts?: { layoutId?: string; slideMasterId?: string; position?: number }): SlideBuilder;
  deleteSlide(n: number | string): void;
  reorderSlide(n: number | string, toPosition: number): void;
}`,
  layout: `// Deterministic layout helpers (points, zero-overlap math)
interface Rect { left: number; top: number; width: number; height: number }
interface DeckLayoutHelpers {
  layoutGrid(opts: { left: number; top: number; width: number; height: number; cols: number; rows: number; gapX?: number; gapY?: number }): Rect[];
  layoutSplit(opts: { left: number; top: number; width: number; height: number; ratios: number[]; direction?: 'horizontal' | 'vertical'; gap?: number }): Rect[];
}`,
  shapes: `// Shapes, cards, text & styling (all coordinates in points; 1pt = 1/72in)
interface FontSpec { size?: number; bold?: boolean; italic?: boolean; color?: string; name?: string }
interface SlideBuilder {
  setBackground(hexColor: string): SlideBuilder;
  addText(text: string, opts: Rect & { name?: string; fill?: string; font?: FontSpec }): SlideBuilder;
  addShape(geometry: string, opts: Rect & { text?: string; name?: string; fill?: string; lineVisible?: boolean; lineColor?: string; lineWeight?: number; font?: FontSpec }): SlideBuilder;
  addCard(opts: Rect & { title: string; body: string; fill?: string; borderColor?: string; titleColor?: string; bodyColor?: string; fontName?: string; name?: string }): SlideBuilder;
  setText(shapeId: string, text: string, font?: FontSpec): SlideBuilder;
  setStyle(shapeId: string, opts: { fill?: string; lineVisible?: boolean; lineColor?: string; lineWeight?: number; font?: FontSpec }): SlideBuilder;
  setGeometry(shapeId: string, opts: Partial<Rect>): SlideBuilder;
  deleteShapes(shapeIds: string[]): SlideBuilder;
}`,
  tables: `// Native PowerPoint tables
interface SlideTableBuilder {
  addTable(rows: number, cols: number, opts: Rect & { values?: string[][] }): SlideBuilder;
}`,
}

export function getSdkReference(query: SdkQuerySlice = 'all'): {
  query: SdkQuerySlice
  dts: string
  limits: Record<string, number>
} {
  const dts =
    query === 'all'
      ? [SDK_SLICES.slide, SDK_SLICES.layout, SDK_SLICES.shapes, SDK_SLICES.tables].join('\n\n')
      : SDK_SLICES[query]
  return {
    query,
    dts,
    limits: {
      maxCommands: MAX_BATCH_COMMANDS,
      maxTimeoutMs: MAX_SCRIPT_TIMEOUT_MS,
      maxResultBytes: MAX_SCRIPT_RESULT_BYTES,
    },
  }
}
