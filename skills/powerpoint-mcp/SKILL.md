---
name: powerpoint-mcp
description: Edit, inspect, render, and quality-gate live PowerPoint decks or local .pptx files using the 7-tool PowerPoint MCP v2 surface.
---

# PowerPoint MCP v2

Seven tools, 1-based slide numbers, and pure JSON responses. Target support is explicit per tool below (`live` = `{ presentationId }` via the PowerPoint add-in; `file` = `{ filePath }` for a local `.pptx`).

## Tools

| Tool | Targets | Use when |
|---|---|---|
| `deck_status` | bridge / daemon | Verify bridge health (5 layers: server, daemon, add-in, PowerPoint, deck) and list open presentations. |
| `deck_read` | `live`, `file` | Read `summary`, `slide`, `layouts`, `theme`, `notes`, `search` (substring or `regex: true`), `sdk` (`.d.ts` slices), or `xml` (`partPath`). |
| `deck_edit` | `live` | Batch live edits (`compose`, `addSlide`, `duplicateSlide`, `deleteSlide`, `reorderSlide`, `addTextBox`, `addShape`, `addTable`, `setText`, `setStyle`, `setGeometry`, `deleteShapes`, `setBackground`, `setNotes`, `insertChart`, `insertImage`, `insertIcon`) with `expectedRevision` CAS and automatic Tier-1 lint. |
| `deck_exec` | `live` | Compile a JS script against the `deck` SDK in a bounded worker (`deck_read(view: "sdk")`) and execute in minimal round-trips. |
| `deck_render` | `live`, `file` | Render slides to cached PNGs (live `getImageAsBase64` or offline LibreOffice) with optional `annotate: true` shape-ID overlays. |
| `deck_check` | `live`, `file` | Run Tier-1 deterministic lint, generate a cross-family visual review bundle (default on Tier-1 pass), and record `mode: "submitVerdict"` against the shared daemon store. |
| `deck_assets` | `file` / local | `searchIcons`, `inspectImage`, `loadBrand`, `validateBrand`, `extractBrand`, or offline `patchDeck` (`hideSlide`, `unhideSlide`, `setThemeColors`, `setThemeFonts`). |

## Workflow

1. **Check & read first**: Call `deck_status()`, then `deck_read(view: "summary")`. Capture `revision` before editing.
2. **Author cleanly**:
   - Prefer `deck_edit` with `op: "compose"` (`title`, `bullets`, `card-grid`, `stat-panel`, `two-column`, `quote`, `table`, `chart`) — resolves live canvas dimensions, enforces margins, font floors, WCAG contrast, non-overlapping geometry, and native OOXML charts.
   - Use `deck_exec` for custom multi-slide layouts; inspect compact API slices with `deck_read(view: "sdk", query: "layout" | "shapes" | "charts" | "media" | "notes")`.
   - Always pass `expectedRevision` on follow-up edits. If an error returns `COMMAND_OUTCOME_UNKNOWN`, re-read before retrying.
3. **Quality gate before delivery**:
   - Run `deck_check(authorModelFamily: "<your-family>")` — when Tier-1 has 0 errors, a `visualReviewBundle` with annotated PNG paths, rubric, and `verdictSchema` is returned automatically.
   - Pass the rendered PNGs and rubric to a **different model family** reviewer (e.g., Claude ↔ Codex ↔ Gemini). Never self-verify.
   - Submit the reviewer's verdict with `deck_check(mode: "submitVerdict", verdict: ...)`. Fix any failed criterion, re-render, and re-verify until `gateStatus: "PASS"` with `coverage: "whole-deck"`.
4. **Offline deck-level edits**: PowerPoint's live API cannot hide slides or change theme colors/fonts. Save/close the deck and use `deck_assets(action: "patchDeck", filePath, ops)`.
