# PowerPoint MCP v2 — First-Principles Architecture Specification

> Traces directly to [docs/INTENT.md](INTENT.md). Synthesizes the cross-family architecture debate (Claude + Gemini 4 Neon High) and independent Codex review into an implementable engineering contract.

## 1. Design Goals (from `docs/INTENT.md`)

1. **Works the first time:** One-step install across Claude Code, Codex, and Antigravity (`agy`), zero runtime `node_modules`, auto-spawned shared bridge daemon, and 5-layer diagnostics (`deck_status`) pointing to the exact failing layer and fix.
2. **Cheap to use:** Replace 26 overlapping tools with **7 orthogonal tools**, 1-based slide numbers, compact structured JSON everywhere, and file-first renders. Working hypotheses (to be measured against a fixed v0.6 baseline before locking hard budgets): ~70%+ schema reduction and ≥60% total tool I/O reduction on a fixed 10-slide build + 3-slide revision benchmark.
3. **Excellent output:** Deterministic Tier-1 checks over a shared `DeckModel` IR run automatically on edits and before done, paired with file-first annotated renders and a closed-loop Tier-2 binary-checklist visual review graded by a **different model family**.
4. **Production process:** Lean workflow skill (`outline → build → render → check → cross-family visual review → record verdict → fix`) backed by code-enforced checks rather than prose.
5. **Proved by automated E2E:** Three-ring E2E strategy with explicit host-verification accounting — a skipped host test is reported as `UNVERIFIED_HOST`, never `PASSED`.

---

## 2. Resolved Design Decisions

| Open Question (`INTENT.md`) | Decision | Rationale |
|---|---|---|
| **Tool surface** | **7 tools:** `deck_status`, `deck_read`, `deck_edit`, `deck_exec`, `deck_render`, `deck_check`, `deck_assets`. Legacy 26 tools remain opt-in via `--legacy-tools` / `POWERPOINT_MCP_LEGACY_TOOLS=1`. | Removes 20+ overlapping read/edit tools, unifies 1-based indexing and pure JSON responses (#107), and preserves a reversible escape hatch. |
| **Script execution (`deck_exec`)** | **Trusted harness-authored script → validated command plan → 1 WS batch round-trip.** Scripts run in a dedicated, resource-bounded Node execution boundary (hard timeout, memory ceiling, command-count cap, result-size cap) against a typed `deck` SDK that builds a declarative command plan. The server validates the entire plan against a strict Zod schema *before* sending one `executeBatch` command to the add-in's trusted `pp` interpreter. `rawOfficeJs` is an explicitly privileged escape hatch, disabled by default (`POWERPOINT_MCP_ALLOW_RAW_OFFICEJS=1`). | Preserves single-round-trip speed while never claiming `node:vm` is an untrusted-code sandbox. Separating plan generation from validated execution guarantees malformed scripts cannot reach Office.js. |
| **Backends (Live vs `.pptx` file)** | **One `DeckModel` IR, two read extractors:** `LiveOfficeBackend` (ground truth) + `PptxFileBackend` (offline read/check/render in CI without PowerPoint). Full live-SDK file-write parity is deferred to avoid split-brain conflicts with an open PowerPoint deck; `deck_assets(action: "patchDeck")` provides a safe offline `.pptx` deck-level patcher (defaulting to a separate output file; explicit `inPlace: true` with canonical path + mtime/size concurrency check + atomic swap). | Delivers headless CI quality gates and solves silent deck-level drops (hide slide, theme colors/fonts) without risking corruption of an open AutoSave deck. |
| **Rendering for checks** | **File-first `deck_render`:** Live PowerPoint (`getImageAsBase64`, PowerPointApi 1.8+) for live ground truth; LibreOffice headless (`soffice --convert-to pdf` + `pdftoppm -png`) for offline `.pptx` CI regression. PNGs written to an owner-only `0700` cache directory keyed by full composite render hash, optional `annotate: true` shape-ID overlays, `inline: true` opt-in. | Eliminates multi-thousand-token screenshot blasts while invalidating cache cleanly whenever slide, layout, master, theme, asset, renderer, DPI, or annotation settings change. |
| **Visual reviewer invocation** | **Harness-driven closed-loop gate:** `deck_check` never makes hidden LLM calls or shells out to bare CLIs. `deck_check` emits a revision-bound `visualReviewBundle` (annotated PNG paths, rubric, JSON schema) and accepts `submitVerdict` to validate the reviewer's verdict, enforce cross-family authorship (`reviewerModelFamily !== authorModelFamily`), invalidate on subsequent deck edits, and compute the combined final quality-gate verdict (`tier1Passed && tier2Passed`). | Preserves cost visibility, respects sandboxed harnesses, enforces true cross-family verification, and closes the quality gate loop. |
| **Office.js API surface** | Exploit GA `PowerPointApi 1.8–1.10` (`getImageAsBase64`, tables, `slide.background.fill`, `themeColorScheme`, `lineFormat`, `shape.adjustments`) for in-place edits that preserve view position (#171). Keep OOXML export/reimport strictly for charts, speaker notes, and advanced typography — hardened with insert-before-delete atomicity (CH05). | Minimizes view-resetting reimports and prevents data loss on failed reimports. |
| **Startup & transport** | **STDIO-first bundled CLI + detached shared bridge daemon (`--daemon`).** Single zero-`node_modules` `dist/index.cjs`. STDIO MCP clients attach to (or atomically spawn) a per-user daemon over a `0600` Unix socket inside an owner-only `0700` dir (or bearer-authenticated loopback HTTP IPC fallback), with protocol-version negotiation. Repo `.mcp.json` uses STDIO so fresh checkouts never hit `ECONNREFUSED`. | Fixes both observed startup failures (v0.1.0 missing `node_modules`; source checkout `ECONNREFUSED` on `:3001`) and keeps PowerPoint connected across multiple agent sessions. |
| **Hosts & E2E** | Ring 1 (CI-required, Linux): offline `.pptx` + LibreOffice + pixel/text verification + daemon/MCP/simulated-addin E2E + zero-`node_modules` clean-room test + token benchmark. Ring 2 (M365-gated): PowerPoint Web Playwright E2E — required for host-facing changes when credentials exist; skipped runs report `UNVERIFIED_HOST`, never `PASSED`. Ring 3 (manual/pre-release): macOS desktop PowerPoint. | Honest host-verification accounting while making every PR pass deep automated E2E on Linux CI. *(Note: requiring live M365 PowerPoint on every PR needs CI M365 credentials; tracked in Monday owner review.)* |

---

## 3. Target Capability Matrix (Live vs File)

Every tool accepts an optional `target`: live `presentationId` (default when a live deck is connected) or `{ filePath: "/path/to/deck.pptx" }`. Unsupported operations fail fast with structured error code `UNSUPPORTED_TARGET_OP` before any mutation.

| Tool / Operation | Live PowerPoint (`live`) | Local `.pptx` File (`file`) |
|---|---|---|
| `deck_status` | Full 5-layer diagnostics + live decks | Server/daemon status + file inspection readiness |
| `deck_read` (`summary`, `slide`, `layouts`, `theme`, `notes`, `search`, `xml`) | Supported (via live extractor + cached zip) | Supported (via offline `PptxFileBackend`) |
| `deck_read` (`sdk`) | Supported (static `.d.ts` slices) | Supported (static `.d.ts` slices) |
| `deck_edit` (surgical ops + `compose`) | Supported (serialized per presentation) | `UNSUPPORTED_TARGET_OP` (v1 offline write deferred; use `deck_assets.patchDeck` for deck-level patches) |
| `deck_exec` (`deck` SDK batch) | Supported (1 WS batch round-trip) | `UNSUPPORTED_TARGET_OP` |
| `deck_render` | Supported (`getImageAsBase64` live driver) | Supported (LibreOffice `soffice` + `pdftoppm` driver) |
| `deck_check` (Tier 1 + Tier 2 bundle + `submitVerdict`) | Supported | Supported |
| `deck_assets` (`searchIcons`, `inspectImage`, `loadBrand`, `validateBrand`) | Supported | Supported |
| `deck_assets` (`patchDeck`: `hideSlide`, `unhideSlide`, `setThemeColors`, `setThemeFonts`) | `UNSUPPORTED_LIVE_OP` (fails loudly; never silently drops) | Supported (defaults to new output file; explicit `inPlace: true` with conflict checks) |

---

## 4. The 7-Tool MCP Surface

All tools use **1-based slide numbers** (`1..N`, ranges like `"1-3,5"`), return **pure structured JSON** (no mixed prose — #107), and carry MCP annotations (`readOnlyHint`, `idempotentHint`, `destructiveHint` — #52).

### 4.1 `deck_status` (readOnly)
5-layer diagnostic probe and target discovery:
- Checks in order: `server` (version, transport, bundle mode, Node version) → `daemon` (attached/standalone, pid, socket/ports, protocolVersion) → `addin` (connected WS clients, liveness `lastSeenAt`) → `powerpoint` (host platform, Office.js capability set matrix 1.1–1.10) → `deck` (presentations with stable `presentationId`, canonical `filePath`, revision, slide count, dimensions).
- Returns `{ healthy, layers: [{ layer, status: "ok" | "warn" | "error", detail, fix? }], presentations, nextAction? }`.

### 4.2 `deck_read` (readOnly)
Cost-aware, view-based reader backed by `DeckModel` IR:
- `view: "summary"` (default): dimensions, primary + per-master themes, deck `revision`, slide list `{ slide, id, layout, title, shapeCount, hasNotes, hidden }`.
- `view: "slide"`: normalized `DeckModel` shapes (id, name, type, placeholder role/idx, bounds in pt, rotation, zOrder, groupId, text, run-level typography, resolved/unresolved colors, fill, table/chart summary, notes) for selected `slides`, with optional `fields` filter.
- `view: "layouts"`: master/layout catalog using `(masterIndex, layoutIndexInMaster, idx)` identity (`<p:sldLayoutIdLst>` order preserving ordinals + ECMA-376 default `idx=0`).
- `view: "theme"`: per-master resolved theme color schemes (`dk1..accent6` as concrete `#RRGGBB` hex, resolving `<a:sysClr lastClr>`) and major/minor fonts.
- `view: "notes"`: speaker notes for selected `slides`.
- `view: "search"`: text/regex grep across shapes, tables, and notes.
- `view: "sdk"`: compact `.d.ts` API slices (~350 tok) for `deck_exec` (`query?: "all" | "slide" | "layout" | "shapes" | "charts" | "notes"`).
- `view: "xml"`: escape-hatch raw OOXML part read.

### 4.3 `deck_edit` (mutating)
Single declarative mutation tool accepting `ops: EditOp[]` and optional `expectedRevision`:
- **Surgical ops:** `addSlide`, `duplicateSlide`, `deleteSlide`, `reorderSlide`, `setText`, `setNotes`, `setStyle`, `setGeometry`, `deleteShapes`, `setBackground`, `insertChart`, `insertImage`, `insertIcon`.
- **Declarative `compose` op:** `{ op: "compose", slide?, layout?, template: "title" | "bullets" | "card-grid" | "stat-panel" | "two-column" | "quote" | "table" | "chart", content, themeOverride? }`. Runs the constraint kernel (bounds, margins, font floor, contrast, non-overlap auto-reflow) **before** emit.
- **Concurrency & partial failure contract:**
  - Mutations are serialized per presentation via a FIFO queue.
  - 1-based slide numbers are resolved to stable slide IDs at operation start; if `expectedRevision` is provided and differs from current revision, returns `STALE_REVISION` with zero mutations.
  - On partial failure inside a multi-op call, returns `{ revision, completed: OpResult[], failed: OpError | null, unattempted: number[], lintSummary }` — never claims transactional atomicity where Office.js cannot roll back, and never auto-retries after `CommandOutcomeError('unknown')`.
- **Mutate↔Verify pairing:** Automatically runs Tier-1 checks on touched slides unless `skipLint: true`.

### 4.4 `deck_exec` (mutating)
Scripted typed `deck` SDK execution:
- **Trust boundary:** Accepts trusted harness-authored scripts (same trust boundary as local MCP tool execution) and executes them inside a bounded helper execution context with strict caps: `timeoutMs` (default 10,000, max 30,000), `maxCommands` (default 200), `maxResultBytes` (default 256 KiB).
- **Plan validation:** SDK calls (`deck.slide(n)`, `deck.addSlide(...)`, `deck.layoutGrid(...)`, `deck.layoutSplit(...)`, `s.addText(...)`, `s.addCard(...)`, `s.addTable(...)`, `s.addChart(...)`, `s.setNotes(...)`, `s.setBackground(...)`, `s.addIcon(...)`, `s.addImage(...)`) append to an internal command plan. Before touching PowerPoint, the server validates the entire command plan against a strict Zod schema (`BatchCommandSchema`) and dispatches a single `executeBatch` command to the add-in's `pp` interpreter.
- **Privileged escape hatch:** `rawOfficeJs: true` is disabled by default unless `POWERPOINT_MCP_ALLOW_RAW_OFFICEJS=1` is set (or explicitly enabled in server config).

### 4.5 `deck_render` (readOnly)
File-first slide renderer with composite cache invalidation:
- **Live driver:** `slide.getImageAsBase64`.
- **Offline driver:** LibreOffice headless (`soffice --headless --convert-to pdf`) + `pdftoppm -png -r <dpi>`.
- **Cache identity:** SHA-256 over `{ effectiveSlideXml, layoutXml, masterXml, themeXml, referencedAssetHashes, rendererId, rendererVersion, width, dpi, annotate }`. Changing a master, theme, or shared image invalidates affected slide renders automatically.
- **Cache privacy & lifecycle:** Written inside an owner-only `0700` directory (`~/.cache/powerpoint-mcp/renders` or explicit `outDir`) with automatic LRU/TTL pruning (default 24h / 200 MiB) and an explicit `clearCache: true` option for confidential decks.
- **Annotation (`annotate: true`):** Writes a sibling annotated SVG/PNG overlay labeling every shape with its stable `id` and bounding box.
- **Inline (`inline: true`):** Opt-in base64 PNG MCP image block.

### 4.6 `deck_check` (readOnly + verdict recording)
Closed-loop tiered quality gate over `DeckModel` IR + `QualityProfile`:
- **Tier 1 (Deterministic Linters — free, always first):**
  Every finding carries `{ ruleId, severity: "error" | "warn" | "info", confidence: "confirmed" | "suspected" | "unevaluated", slide, shapeIds, message, measured?, threshold? }`:
  1. `bounds` (error, confirmed): shape extends outside slide canvas.
  2. `margin` (warn, confirmed): content shape closer than `minMarginPt` (default 36pt = 0.5") to edge.
  3. `overlap` (warn, confirmed/suspected): **container-aware** pairwise overlap — ignores containment (child inside card/container or background); marks rotated-shape overlaps as `suspected`.
  4. `alignment` (warn, confirmed): near-aligned peer shapes off by 2–12pt.
  5. `contrast` (error, confirmed / info unevaluated): WCAG 2.1 contrast (`4.5:1` body, `3.0:1` large ≥18pt or ≥14pt bold) when fg & bg resolve cleanly; emits `unevaluated` (never false-positive error) for transparent/gradient/image fills.
  6. `palette` (warn / error with brand pack, confirmed): resolved colors outside theme/brand palette ± tolerance.
  7. `typography_floor` (error, confirmed): text run below `minFontSizePt` (**single consistent default: 14pt**, configurable in `QualityProfile`).
  8. `typography_font` (warn, confirmed): font family outside theme/brand whitelist.
  9. `empty_text` / `unused_placeholder` (error/warn, confirmed): empty text box or untouched placeholder prompt.
  10. `tiny_shape` (warn, confirmed): non-line shape < 10pt in both dimensions.
  11. `background_cover` (error, confirmed): opaque shape covering ≥90% of slide area over a layout.
  12. `text_overflow` (warn, suspected): conservative line-wrap height estimate exceeding shape height by >15% (marked `suspected`, reconciled against render).
  13. `chart_structure` (error, confirmed): series/category length mismatch or non-finite values.
- **Tier 2 (Cross-Family Visual Review Bundle & Verdict Gate):**
  - Mode `check` (default): runs Tier 1; when Tier 1 has zero errors (or `includeVisualBundle: true`), renders slides to disk (with `annotate: true`) and returns a revision-bound `visualReviewBundle`: `{ deckRevision, authorModelFamily, recommendedReviewerFamilies, rubric, passThreshold: 0.85, images, verdictSchema }`.
  - Mode `submitVerdict`: accepts `{ deckRevision, authorModelFamily, reviewerModelFamily, allowSameFamilyWaiver?, criteria: [{ id, passed, evidence, shapeIds? }] }`. Validates schema, rejects `reviewerModelFamily === authorModelFamily` unless explicitly waived, rejects stale `deckRevision`, computes fraction passed, stores verdict bound to `deckRevision` (automatically invalidated on any subsequent edit), and returns `{ gateStatus: "PASS" | "FAIL", tier1Passed, tier2Passed, score, failedCriteria }`.

### 4.7 `deck_assets` (mixed)
- `action: "searchIcons"`: search bundled Fluent UI System Icons index (`server/icons.ts`).
- `action: "inspectImage"`: validate local image path and read format/dimensions (PNG/JPEG/SVG/WebP) without sending bytes into context.
- `action: "loadBrand"` / `"validateBrand"`: load/validate a Zod-typed brand pack (`tokens`, `layoutRoles`, `protectedAssets`) or extract one from a reference `.pptx`.
- `action: "patchDeck"`: safe offline `.pptx` deck-level patcher supporting `hideSlide`, `unhideSlide`, `setThemeColors`, and `setThemeFonts` *(section XML editing deferred to v2.1)*.
  - **Safety contract:** defaults to writing `<stem>.patched.pptx` (or explicit `outputPath`); requires explicit `inPlace: true` to overwrite source. Resolves canonical path via `realpathSync`, checks live bridge connections for canonical path conflict, snapshots source `mtimeMs` + `size` before read and re-verifies before atomic temp-write → ZIP/XML validation → `renameSync` (preserving original on failure). Enforces ZIP entry count (≤2,000) and uncompressed size (≤100 MiB) limits.

---

## 5. `DeckModel` IR & Color Resolution

Shared Zod schema in `server/v2/deck-model.ts`:
- `DeckModel`: `{ source: "live" | "file", filePath?, revision, slideWidth, slideHeight, themes: ResolvedTheme[], theme: ResolvedTheme, layouts: LayoutModel[], slides: SlideModel[] }` (supporting multi-master per-master themes + slide-level overrides).
- `ShapeModel`: `{ id, name, type, placeholder?: { type, idx }, bounds: { left, top, width, height }, rotationDeg, zOrder, groupId?, fill: ResolvedFill, line?, text?: { fullText, paragraphs: ParagraphModel[], marginsPt?, wrap?, autoFit? }, table?, chart? }`.
- `ResolvedColor`: `{ status: "resolved", hex: "#RRGGBB", alpha?: number }` or `{ status: "unresolved", reason: string }`.
- `ResolvedFill`: `{ kind: "solid", color } | { kind: "none" } | { kind: "gradient" | "picture" | "pattern" | "inherited" | "unknown", resolvedColor?: ResolvedColor }`.
- **Color resolution chain (`resolveColor`):** handles `<a:srgbClr>`, `<a:sysClr lastClr>`, `<a:schemeClr>` via master `<p:clrMap>` (`tx1→dk1`, `bg1→lt1`, etc.), and DrawingML color transforms (`tint`, `shade`, `lumMod`, `lumOff`, `alpha`), plus slide → layout → master background inheritance.

---

## 6. Daemon Trust Model & Installation Lifecycle

### 6.1 Daemon Trust & IPC
- Socket directory: `~/.cache/powerpoint-mcp/` created with mode `0700`; Unix socket `daemon.sock` bound with mode `0600` (overridable via `POWERPOINT_MCP_SOCKET`).
- Ownership check: before attaching or unlinking a stale socket, verify directory & socket `lstat` UID matches `process.getuid()`.
- Atomic spawn: uses exclusive lockfile (`wx` flag) so simultaneous MCP client startups spawn exactly one daemon; losing racers wait briefly and attach.
- Protocol negotiation: every IPC handshake carries `{ protocolVersion: 1, clientVersion }` — mismatched daemon returns actionable error (`Restart daemon via --daemon-stop`).
- Loopback HTTP IPC fallback (when Unix sockets are unavailable): requires a per-daemon 256-bit random bearer token persisted in a `0600` token file.
- WebSocket add-in endpoint (`127.0.0.1:8080`, opt-in TLS `8443`): preserves strict Origin allowlist (`http(s)://localhost:<port>`) and M0 `ConnectionPool` guarantees (`CommandOutcomeError`, heartbeat/liveness, duplicate-socket pruning).
- Trust boundary: all MCP sessions running under the same OS user account share the local daemon and live PowerPoint presentations (serialized per presentation).

### 6.2 Installation Lifecycle
- **Supported platforms:** macOS (live PowerPoint desktop + offline + CI) and Linux (offline + LibreOffice render + CI). Windows is best-effort/deferred for v2.0.
- **Runtime:** Node `>=24` enforced at startup with actionable version error.
- **Single zero-`node_modules` bundle:** `dist/index.cjs` inlines all production dependencies.
- **One-step harness install:**
  - **Repo checkout (Claude Code / Antigravity):** `.mcp.json` runs `node ./dist/index.cjs --stdio --bridge` (auto-attaches/spawns daemon; zero `ECONNREFUSED`).
  - **Codex:** `.codex/config.toml` / `.codex-plugin/plugin.json` wired to STDIO `node ./dist/index.cjs --stdio --bridge`.
  - **PowerPoint Mac add-in:** auto-sideloaded once per version/port (or explicitly via `npm run sideload`); TLS opt-in via `BRIDGE_TLS=1` + `npm run setup-certs`.
  - **Daemon CLI lifecycle:** `--daemon` (run foreground/detached), `--daemon-status`, `--daemon-stop`.

---

## 7. Three-Ring E2E & Measured Token Benchmark

- **Ring 1 (Every PR, Linux CI + `oz`):**
  1. **Offline Golden-Deck E2E + Mutation Guard (V4):** Build `.pptx` fixtures (clean + defect-seeded), extract `DeckModel`, run `deck_check` Tier 1, assert clean passes and every seeded defect trips its exact rule with expected confidence; mutate profile thresholds to prove the gate flips red.
  2. **LibreOffice Render + Cache Invalidation E2E:** Render `.pptx` slides to real PNGs via `soffice` + `pdftoppm`, verify non-empty valid PNG signatures & non-blank pixel variance, verify repeat render hits cache, mutate master/theme via `deck_assets.patchDeck` and assert cache invalidates and produces a visually distinct render, verify `annotate: true` overlay generation.
  3. **Daemon, Concurrency & Live-Protocol E2E:** Spawn real STDIO MCP clients + detached daemon + simulated WebSocket add-in (`pp` batch interpreter); exercise all 7 tools end-to-end, prove concurrent startup creates one daemon, prove multi-client sharing + first-client exit keeps add-in alive, prove stale `expectedRevision` rejection, prove partial-batch reporting, prove `deck_check` `submitVerdict` cross-family enforcement & edit invalidation, and prove all 5 `deck_status` fault layers.
  4. **Clean-Room Zero-`node_modules` Bundle E2E:** Copy `dist/index.cjs` + `addin/` into an isolated `/tmp` dir with no `node_modules` anywhere in its ancestor path, launch STDIO MCP, call `initialize` → `tools/list` (assert 7 tools) → `deck_status`.
  5. **Measured Token Benchmark (V7):** Fixed 10-slide build + 3-slide revision benchmark (fixed outline, fixed revision prompts, counting tool schemas + SDK discovery + edits + retries + quality checks) comparing v0.6 (26 tools) baseline vs v2 (7 tools), reporting measured savings cleanly.
- **Ring 2 (PowerPoint Web, M365-gated):** Existing Playwright suite (`e2e/`). Required for host-facing changes when M365 credentials are present; skipped runs report `UNVERIFIED_HOST`.
- **Ring 3 (PowerPoint for Mac desktop):** Pre-release live verification checklist.

---

## 8. Epic Disposition (Superseding Old Roadmap E00–E17)

| V2 Epic | Scope | Old Epics Absorbed / Superseded |
|---|---|---|
| **V2-E1** | `DeckModel` IR, color resolution & Tier-1 deterministic quality engine | E02 (#136), E03 (#137), E04 (#138) |
| **V2-E2** | File-first renderer (Live + LibreOffice), composite cache, annotation & closed-loop Tier-2 visual gate | E05 (#139), E09 (#143), E10 (#144) |
| **V2-E3** | Shared bridge daemon, trust model, zero-`node_modules` packaging, 5-layer diagnostics & add-in `pp` batcher | E01 (#135), #22, #102 |
| **V2-E4** | Clean 7-tool MCP surface, validated `deck_exec` SDK & declarative `compose` engine | E07 (#141), E08 (#142), E11 (#145), E12 (#146), E15 (#149), #52, #98, #107 |
| **V2-E5** | Brand packs, assets & safe offline `.pptx` deck patcher | E13 (#147), E14 (#148), #42 |
| **V2-E6** | Lean production workflow skill, 3-ring E2E & measured token benchmark | E06 (#140), E16 (#150), E17 (#151) |

*(M0 / E00 #125 bridge fixes already landed in #166–#170 and are preserved verbatim inside `server/bridge.ts`.)*
