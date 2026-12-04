import { Worker } from 'node:worker_threads'
import { z } from 'zod'
import { HexColorSchema, normalizeHex } from './deck-model.ts'

// ---------------------------------------------------------------------------
// Strict Zod schema for validated `executeBatch` + OOXML plan operations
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
    /** Plan-local unique reference token (e.g. "$created:0") resolved to host slideId during execution. */
    refId: z.string().min(1).max(64).optional(),
  })
  .strict()

export const DuplicateSlideOpSchema = z
  .object({
    op: z.literal('duplicateSlide'),
    ...SlideRefFields,
    insertAfter: z.number().int().min(1).optional(),
    insertAfterSlideId: z.string().min(1).optional(),
    refId: z.string().min(1).max(64).optional(),
  })
  .strict()
  .refine(hasSlideRef, SLIDE_REF_MSG)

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
    font: FontSpecSchema.optional(),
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

export const SetNotesOpSchema = z
  .object({
    op: z.literal('setNotes'),
    ...SlideRefFields,
    text: z.string(),
  })
  .strict()
  .refine(hasSlideRef, SLIDE_REF_MSG)

export const ChartTypeSchema = z.enum(['column', 'bar', 'line', 'pie', 'doughnut', 'area'])
export type ChartType = z.infer<typeof ChartTypeSchema>

export const InsertChartOpSchema = z
  .object({
    op: z.literal('insertChart'),
    ...SlideRefFields,
    chartType: ChartTypeSchema.default('column'),
    title: z.string().min(1),
    categories: z.array(z.string().min(1)).min(1),
    series: z
      .array(
        z.object({
          name: z.string().min(1),
          values: z.array(z.number().finite()).min(1),
        }),
      )
      .min(1),
    left: z.number().finite().optional(),
    top: z.number().finite().optional(),
    width: z.number().positive().finite().optional(),
    height: z.number().positive().finite().optional(),
    options: z
      .object({
        stacked: z.boolean().optional(),
        showDataLabels: z.boolean().optional(),
        showLegend: z.boolean().optional(),
        legendPosition: z.enum(['t', 'b', 'l', 'r']).optional(),
      })
      .strict()
      .optional(),
  })
  .strict()
  .refine(hasSlideRef, SLIDE_REF_MSG)
  .refine((v) => v.series.every((s) => s.values.length === v.categories.length), {
    message: 'Every chart series must have the same number of values as categories',
  })

export const InsertImageOpSchema = z
  .object({
    op: z.literal('insertImage'),
    ...SlideRefFields,
    source: z.string().min(1),
    sourceType: z.enum(['file', 'url', 'base64']).default('file'),
    left: z.number().finite().optional(),
    top: z.number().finite().optional(),
    width: z.number().positive().finite().optional(),
    height: z.number().positive().finite().optional(),
    color: HexColorSchema.transform(requireHex).optional(),
  })
  .strict()
  .refine(hasSlideRef, SLIDE_REF_MSG)

export const InsertIconOpSchema = z
  .object({
    op: z.literal('insertIcon'),
    ...SlideRefFields,
    iconId: z.string().min(1).optional(),
    query: z.string().min(1).optional(),
    style: z.enum(['regular', 'filled']).optional(),
    color: HexColorSchema.transform(requireHex).optional(),
    left: z.number().finite().optional(),
    top: z.number().finite().optional(),
    width: z.number().positive().finite().optional(),
    height: z.number().positive().finite().optional(),
  })
  .strict()
  .refine(hasSlideRef, SLIDE_REF_MSG)
  .refine((v) => Boolean(v.iconId || v.query), {
    message: 'insertIcon requires either `iconId` or `query`',
  })

export const BatchOpSchema = z.union([
  AddSlideOpSchema,
  DuplicateSlideOpSchema,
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
  SetNotesOpSchema,
  InsertChartOpSchema,
  InsertImageOpSchema,
  InsertIconOpSchema,
])
export type BatchOp = z.infer<typeof BatchOpSchema>
export type BatchOpInput = z.input<typeof BatchOpSchema>

export const MAX_BATCH_COMMANDS = 200
export const DEFAULT_SCRIPT_TIMEOUT_MS = 10_000
export const MAX_SCRIPT_TIMEOUT_MS = 30_000
export const MAX_SCRIPT_RESULT_BYTES = 262_144
const MAX_SERIALIZED_PLAN_BYTES = 4 * 1024 * 1024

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
// Terminable, resource-bounded `deck` SDK plan compiler (trusted harness scripts)
// NOTE: Runs script evaluation, op capture, and JSON serialization together
// inside a dedicated Worker thread with V8 heap limits and a hard wall-clock
// termination deadline. Only plain JSON strings cross back to the host, where
// `BatchPlanSchema.parse()` validates every command before touching PowerPoint.
// This provides bounded execution for trusted harness scripts — it is NOT an
// untrusted-code security sandbox.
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

const SDK_WORKER_BOOTSTRAP = `
const { parentPort, workerData } = require('node:worker_threads');
const vm = require('node:vm');

const { script, timeoutMs, maxCommands, maxResultBytes, maxPlanBytes, slideWidth, slideHeight } = workerData;

function layoutGrid(opts) {
  const cols = Math.max(1, Math.floor(opts.cols));
  const rows = Math.max(1, Math.floor(opts.rows));
  const gapX = opts.gapX ?? 16;
  const gapY = opts.gapY ?? 16;
  const cellW = (opts.width - gapX * (cols - 1)) / cols;
  const cellH = (opts.height - gapY * (rows - 1)) / rows;
  if (cellW <= 0 || cellH <= 0) {
    throw new Error('INVALID_GRID: cell dimensions (' + cellW.toFixed(1) + 'x' + cellH.toFixed(1) + ') must be positive');
  }
  const rects = [];
  for (let r = 0; r < rows; r++) {
    for (let c = 0; c < cols; c++) {
      rects.push({
        left: Math.round((opts.left + c * (cellW + gapX)) * 100) / 100,
        top: Math.round((opts.top + r * (cellH + gapY)) * 100) / 100,
        width: Math.round(cellW * 100) / 100,
        height: Math.round(cellH * 100) / 100,
      });
    }
  }
  return rects;
}

function layoutSplit(opts) {
  if (!Array.isArray(opts.ratios) || opts.ratios.length === 0) {
    throw new Error('INVALID_SPLIT: ratios must be a non-empty array of positive numbers');
  }
  const sum = opts.ratios.reduce((acc, r) => acc + r, 0);
  if (!Number.isFinite(sum) || sum <= 0 || opts.ratios.some((r) => !Number.isFinite(r) || r <= 0)) {
    throw new Error('INVALID_SPLIT: all ratios must be positive finite numbers');
  }
  const dir = opts.direction ?? 'horizontal';
  const gap = opts.gap ?? 18;
  const totalGap = gap * (opts.ratios.length - 1);
  const usable = (dir === 'horizontal' ? opts.width : opts.height) - totalGap;
  if (usable <= 0) {
    throw new Error('INVALID_SPLIT: usable span after gaps must be positive');
  }
  const out = [];
  let cursor = dir === 'horizontal' ? opts.left : opts.top;
  for (const r of opts.ratios) {
    const span = (usable * r) / sum;
    if (dir === 'horizontal') {
      out.push({
        left: Math.round(cursor * 100) / 100,
        top: opts.top,
        width: Math.round(span * 100) / 100,
        height: opts.height,
      });
    } else {
      out.push({
        left: opts.left,
        top: Math.round(cursor * 100) / 100,
        width: opts.width,
        height: Math.round(span * 100) / 100,
      });
    }
    cursor += span + gap;
  }
  return out;
}

try {
  const rawOps = [];
  let createdSeq = 0;

  const pushOp = (op) => {
    if (rawOps.length >= maxCommands) {
      throw new Error('MAX_COMMANDS_EXCEEDED: Script exceeded limit of ' + maxCommands + ' batch operations');
    }
    rawOps.push(op);
  };

  const makeSlideBuilder = (ref) => {
    const builder = {
      setBackground(color) {
        pushOp({ op: 'setBackground', ...ref, color });
        return builder;
      },
      addText(text, opts) {
        pushOp({ op: 'addTextBox', ...ref, text, ...opts });
        return builder;
      },
      addShape(geometry, opts) {
        pushOp({ op: 'addShape', ...ref, geometry, ...opts });
        return builder;
      },
      addCard(opts) {
        const pad = 16;
        const titleH = Math.min(34, Math.max(24, Math.round(opts.height * 0.24)));
        const bodyTop = opts.top + pad + titleH + 6;
        const bodyH = Math.max(28, opts.height - pad * 2 - titleH - 6);
        const baseName = opts.name ?? 'Card';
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
        });
        pushOp({
          op: 'addTextBox',
          ...ref,
          text: opts.title,
          left: opts.left + pad,
          top: opts.top + pad,
          width: Math.max(20, opts.width - pad * 2),
          height: titleH,
          name: baseName + ' Title',
          font: {
            size: 16,
            bold: true,
            color: opts.titleColor ?? '#0F172A',
            ...(opts.fontName ? { name: opts.fontName } : {}),
          },
        });
        pushOp({
          op: 'addTextBox',
          ...ref,
          text: opts.body,
          left: opts.left + pad,
          top: bodyTop,
          width: Math.max(20, opts.width - pad * 2),
          height: bodyH,
          name: baseName + ' Body',
          font: {
            size: 14,
            color: opts.bodyColor ?? '#334155',
            ...(opts.fontName ? { name: opts.fontName } : {}),
          },
        });
        return builder;
      },
      addTable(rows, cols, opts) {
        pushOp({ op: 'addTable', ...ref, rows, cols, ...opts });
        return builder;
      },
      addChart(opts) {
        pushOp({ op: 'insertChart', ...ref, ...opts });
        return builder;
      },
      addImage(opts) {
        pushOp({ op: 'insertImage', ...ref, ...opts });
        return builder;
      },
      addIcon(opts) {
        pushOp({ op: 'insertIcon', ...ref, ...opts });
        return builder;
      },
      setNotes(text) {
        pushOp({ op: 'setNotes', ...ref, text });
        return builder;
      },
      setText(shapeId, text, font) {
        pushOp({ op: 'setText', ...ref, shapeId, text, ...(font ? { font } : {}) });
        return builder;
      },
      setStyle(shapeId, opts) {
        pushOp({ op: 'setStyle', ...ref, shapeId, ...opts });
        return builder;
      },
      setGeometry(shapeId, opts) {
        pushOp({ op: 'setGeometry', ...ref, shapeId, ...opts });
        return builder;
      },
      deleteShapes(shapeIds) {
        pushOp({ op: 'deleteShapes', ...ref, shapeIds });
        return builder;
      },
    };
    return Object.freeze(builder);
  };

  const deckApi = Object.freeze({
    slideWidth,
    slideHeight,
    slide(ref) {
      if (typeof ref === 'number') {
        if (!Number.isInteger(ref) || ref < 1) {
          throw new Error('INVALID_SLIDE_REF: Slide number must be a 1-based integer (got ' + ref + ')');
        }
        return makeSlideBuilder({ slide: ref });
      }
      if (typeof ref === 'string' && ref.length > 0) {
        return makeSlideBuilder({ slideId: ref });
      }
      throw new Error('INVALID_SLIDE_REF: Expected 1-based slide number or non-empty slideId');
    },
    addSlide(opts) {
      const refId = '$created:' + (createdSeq++);
      pushOp({ op: 'addSlide', ...(opts ?? {}), refId });
      return makeSlideBuilder({ slideId: refId });
    },
    duplicateSlide(ref, insertAfter) {
      const refId = '$created:' + (createdSeq++);
      const base = typeof ref === 'number' ? { slide: ref } : { slideId: ref };
      const after = typeof insertAfter === 'number'
        ? { insertAfter }
        : typeof insertAfter === 'string' && insertAfter.length > 0
          ? { insertAfterSlideId: insertAfter }
          : {};
      pushOp({ op: 'duplicateSlide', ...base, ...after, refId });
      return makeSlideBuilder({ slideId: refId });
    },
    deleteSlide(ref) {
      if (typeof ref === 'number') pushOp({ op: 'deleteSlide', slide: ref });
      else pushOp({ op: 'deleteSlide', slideId: ref });
    },
    reorderSlide(ref, toPosition) {
      if (typeof ref === 'number') pushOp({ op: 'reorderSlide', slide: ref, toPosition });
      else pushOp({ op: 'reorderSlide', slideId: ref, toPosition });
    },
    layoutGrid,
    layoutSplit,
  });

  const sandbox = Object.assign(Object.create(null), {
    deck: deckApi,
    Math,
    JSON,
    Number,
    String,
    Boolean,
    Array,
    Object,
  });
  const context = vm.createContext(sandbox, {
    codeGeneration: { strings: false, wasm: false },
  });

  const wrapped = '(function(deck){\\n' + script + '\\n})(deck)';
  const compiled = new vm.Script(wrapped, { filename: 'deck-exec-plan.js' });
  const rawResult = compiled.runInContext(context, { timeout: timeoutMs });

  // Serialize ops and return value INSIDE the timed, terminable worker so
  // pathological getters/proxies cannot escape timeout or block the host loop.
  const opsJson = JSON.stringify(rawOps);
  if (Buffer.byteLength(opsJson, 'utf8') > maxPlanBytes) {
    throw new Error('PLAN_TOO_LARGE: Serialized batch plan exceeds ' + maxPlanBytes + ' bytes');
  }

  let resultJson = null;
  if (rawResult !== undefined) {
    const serialized = JSON.stringify(rawResult);
    if (serialized !== undefined) {
      if (Buffer.byteLength(serialized, 'utf8') > maxResultBytes) {
        throw new Error('RESULT_TOO_LARGE: Script return value exceeds ' + maxResultBytes + ' bytes');
      }
      resultJson = serialized;
    }
  }

  parentPort.postMessage({ ok: true, opsJson, resultJson });
} catch (err) {
  parentPort.postMessage({
    ok: false,
    message: err && err.message ? err.message : String(err),
  });
}
`

/**
 * Compile an untrusted `deck` SDK JavaScript script into a validated `BatchOp[]` plan.
 *
 * Execution & timeout bounds (two-stage):
 * 1. Interruptible worker stage (`node:worker_threads`): runs the user script inside an isolated
 *    `vm.Context` and serializes both `rawOps` (capped at `MAX_SERIALIZED_PLAN_BYTES` = 4 MiB)
 *    and the script return value (capped at `maxResultBytes`) under a hard wall-clock timer
 *    that calls `worker.terminate()` if exceeded.
 * 2. Bounded host validation stage: parses the ≤ 4 MiB JSON payload and validates it against
 *    `BatchPlanSchema` in the host process, then enforces a cumulative elapsed-time check
 *    against `timeoutMs` (this stage is input-size-bounded rather than worker-interruptible).
 */
export async function compileDeckSdkScript(script: string, options: CompileSdkOptions = {}): Promise<CompiledSdkPlan> {
  if (typeof script !== 'string' || script.trim().length === 0) {
    throw new Error('INVALID_SCRIPT: script must be a non-empty string')
  }
  const timeoutMs = Math.min(Math.max(100, options.timeoutMs ?? DEFAULT_SCRIPT_TIMEOUT_MS), MAX_SCRIPT_TIMEOUT_MS)
  const maxCommands = Math.min(Math.max(1, options.maxCommands ?? MAX_BATCH_COMMANDS), MAX_BATCH_COMMANDS)
  const maxResultBytes = Math.min(
    Math.max(1024, options.maxResultBytes ?? MAX_SCRIPT_RESULT_BYTES),
    MAX_SCRIPT_RESULT_BYTES,
  )
  const slideWidth = options.slideWidth ?? 960
  const slideHeight = options.slideHeight ?? 540

  const compileStartedAt = Date.now()
  const workerOutcome = await new Promise<{ opsJson: string; resultJson: string | null }>((resolvePromise, reject) => {
    const worker = new Worker(SDK_WORKER_BOOTSTRAP, {
      eval: true,
      workerData: {
        script,
        timeoutMs,
        maxCommands,
        maxResultBytes,
        maxPlanBytes: MAX_SERIALIZED_PLAN_BYTES,
        slideWidth,
        slideHeight,
      },
      resourceLimits: {
        maxOldGenerationSizeMb: 64,
        maxYoungGenerationSizeMb: 16,
        stackSizeMb: 4,
      },
    })

    let settled = false
    const finish = (err: Error | null, payload?: { opsJson: string; resultJson: string | null }) => {
      if (settled) return
      settled = true
      clearTimeout(timer)
      void worker.terminate()
      if (err) reject(err)
      else resolvePromise(payload!)
    }

    // Hard wall-clock deadline covering script eval + serialization + worker teardown.
    // Adds small worker bootstrap cushion (250ms) so fast timeouts still honor timeoutMs accurately.
    const timer = setTimeout(() => {
      finish(
        new Error(
          `SCRIPT_TIMEOUT: Script compilation/serialization exceeded wall-clock limit of ${timeoutMs}ms (worker terminated)`,
        ),
      )
    }, timeoutMs + 250)

    worker.once('message', (msg: { ok: boolean; opsJson?: string; resultJson?: string | null; message?: string }) => {
      if (!msg.ok) {
        finish(new Error(msg.message ?? 'SCRIPT_ERROR: Worker compilation failed'))
        return
      }
      finish(null, { opsJson: msg.opsJson ?? '[]', resultJson: msg.resultJson ?? null })
    })

    worker.once('error', (err) => {
      finish(new Error(`SCRIPT_WORKER_ERROR: ${err.message}`))
    })

    worker.once('exit', (code) => {
      if (!settled) {
        finish(new Error(`SCRIPT_WORKER_EXIT: Compilation worker exited unexpectedly with code ${code}`))
      }
    })
  })

  // Host receives ONLY strictly size-capped plain JSON strings (no script getters/proxies),
  // validates against BatchPlanSchema, and enforces the overall wall-clock budget.
  if (Buffer.byteLength(workerOutcome.opsJson, 'utf8') > MAX_SERIALIZED_PLAN_BYTES) {
    throw new Error(`PLAN_TOO_LARGE: Serialized batch plan exceeds ${MAX_SERIALIZED_PLAN_BYTES} bytes`)
  }
  if (workerOutcome.resultJson !== null && Buffer.byteLength(workerOutcome.resultJson, 'utf8') > maxResultBytes) {
    throw new Error(`RESULT_TOO_LARGE: Script return value exceeds ${maxResultBytes} bytes`)
  }
  const parsedOpsRaw = JSON.parse(workerOutcome.opsJson) as unknown
  const validatedOps = BatchPlanSchema.parse(parsedOpsRaw)
  const serializedResult = workerOutcome.resultJson !== null ? (JSON.parse(workerOutcome.resultJson) as unknown) : null
  if (Date.now() - compileStartedAt > timeoutMs + 500) {
    throw new Error(`SCRIPT_TIMEOUT: Total script compilation and validation exceeded ${timeoutMs}ms budget`)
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

export type SdkQuerySlice = 'all' | 'slide' | 'layout' | 'shapes' | 'tables' | 'charts' | 'media' | 'notes'

const SDK_SLICES: Record<Exclude<SdkQuerySlice, 'all'>, string> = {
  slide: `// Slide navigation, creation & duplication (1-based slide numbers; each addSlide/duplicateSlide retains its own unique slide ref)
interface DeckSDK {
  readonly slideWidth: number;  // resolved from target presentation canvas
  readonly slideHeight: number; // resolved from target presentation canvas
  slide(n: number | string): SlideBuilder; // 1-based number or slideId
  addSlide(opts?: { layoutId?: string; slideMasterId?: string; position?: number }): SlideBuilder;
  duplicateSlide(n: number | string, insertAfter?: number | string): SlideBuilder;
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
  charts: `// Native OOXML charts (server-side OOXML injection + atomic reimport)
interface SlideChartBuilder {
  addChart(opts: {
    chartType?: 'column' | 'bar' | 'line' | 'pie' | 'doughnut' | 'area';
    title: string;
    categories: string[];
    series: Array<{ name: string; values: number[] }>;
    left?: number; top?: number; width?: number; height?: number;
    options?: { stacked?: boolean; showDataLabels?: boolean; showLegend?: boolean; legendPosition?: 't' | 'b' | 'l' | 'r' };
  }): SlideBuilder;
}`,
  media: `// Images & Fluent UI icons
interface SlideMediaBuilder {
  addImage(opts: { source: string; sourceType?: 'file' | 'url' | 'base64'; left?: number; top?: number; width?: number; height?: number; color?: string }): SlideBuilder;
  addIcon(opts: { iconId?: string; query?: string; style?: 'regular' | 'filled'; color?: string; left?: number; top?: number; width?: number; height?: number }): SlideBuilder;
}`,
  notes: `// Speaker notes (markdown supported; server-side OOXML injection + atomic reimport)
interface SlideNotesBuilder {
  setNotes(markdownText: string): SlideBuilder;
}`,
}

export function getSdkReference(query: SdkQuerySlice = 'all'): {
  query: SdkQuerySlice
  dts: string
  limits: Record<string, number>
} {
  const dts =
    query === 'all'
      ? [
          SDK_SLICES.slide,
          SDK_SLICES.layout,
          SDK_SLICES.shapes,
          SDK_SLICES.tables,
          SDK_SLICES.charts,
          SDK_SLICES.media,
          SDK_SLICES.notes,
        ].join('\n\n')
      : SDK_SLICES[query]
  return {
    query,
    dts,
    limits: {
      maxCommands: MAX_BATCH_COMMANDS,
      defaultTimeoutMs: DEFAULT_SCRIPT_TIMEOUT_MS,
      maxTimeoutMs: MAX_SCRIPT_TIMEOUT_MS,
      maxResultBytes: MAX_SCRIPT_RESULT_BYTES,
    },
  }
}
