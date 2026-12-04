---
name: powerpoint-mcp
description: Create, edit, render, and quality-check live PowerPoint presentations or offline .pptx decks using the 7-tool PowerPoint MCP v2 workflow.
---

# PowerPoint MCP v2 — Production Workflow

## The 7 Tools

Every tool uses **1-based slide numbers** (`1..N`, ranges like `"1-3,5"`), returns **pure JSON**, and accepts `target: { presentationId }` (live) or `target: { filePath }` (local `.pptx`).

| Tool | Purpose |
|---|---|
| `deck_status` | 5-layer health check (`server → daemon → addin → powerpoint → deck`) + open presentations & revisions |
| `deck_read` | Cost-aware views: `summary` (default), `slide`, `layouts`, `theme`, `notes`, `search`, `sdk`, `xml` |
| `deck_edit` | Batched live edits + declarative `compose` templates with revision CAS (`expectedRevision`) and auto Tier-1 lint |
| `deck_exec` | Compile & execute a JS script against the typed `deck` SDK in **1 PowerPoint batch round-trip** |
| `deck_render` | Render slides to cached PNG files (live PowerPoint or offline LibreOffice) with optional `annotate: true` shape-ID overlays |
| `deck_check` | Tier-1 deterministic lint + Tier-2 revision-bound `visualReviewBundle` + closed-loop `submitVerdict` gate |
| `deck_assets` | `searchIcons`, `inspectImage`, `loadBrand`/`validateBrand`/`extractBrand`, and safe offline `.pptx` `patchDeck` |

---

## Mandatory Production Process

Follow this loop for every deck you build or substantially revise:

1. **Preflight (`deck_status` + `deck_read`)**
   - Call `deck_status()` to confirm the bridge/add-in is healthy and obtain `presentationId` + current `revision`.
   - Call `deck_read({ view: "summary" })` (and `view: "theme"` or `view: "layouts"` when matching an existing template). Never dump every slide's shapes up front — read only what you will touch.

2. **Plan the Outline First**
   - Decide the exact slide sequence, one clear message per slide, and the matching template (`title`, `bullets`, `card-grid`, `stat-panel`, `two-column`, `quote`, `table`, `chart`) before mutating PowerPoint.

3. **Build Efficiently (`deck_edit` / `deck_exec`)**
   - **Standard layouts:** Prefer `deck_edit` with `{ op: "compose", template, content, themeOverride }` — the constraint kernel enforces safe margins (`>=48pt`), font floor (`>=14pt`), WCAG 2.1 contrast (`>=4.5:1` body / `>=3.0:1` large), and non-overlapping geometry automatically before emit.
   - **Custom multi-shape slides:** Call `deck_read({ view: "sdk" })` once to load the compact `.d.ts` API (`deck.addSlide`, `deck.layoutGrid`, `deck.layoutSplit`, `s.addCard`, `s.addText`, `s.addShape`, `s.addTable`), then build the slide(s) in a single `deck_exec` call.
   - Pass `expectedRevision` on edits when collaborating across sessions to prevent silent overwrite (`STALE_REVISION`).
   - For deck-level properties not supported by live Office.js (`hideSlide`, `unhideSlide`, `setThemeColors`, `setThemeFonts`), save/close the file and use `deck_assets({ action: "patchDeck", filePath, ops })` (defaults to writing `<stem>.patched.pptx`; pass `inPlace: true` only when safe).

4. **Deterministic Gate First (`deck_check`)**
   - Run `deck_check({ mode: "check" })` across the full deck.
   - Fix **every Tier-1 error** (`bounds`, `contrast`, `typography_floor`, `empty_text`, `background_cover`, `chart_structure`) and resolve layout warnings (`overlap`, `margin`, `alignment`, `text_overflow`) before requesting visual review.

5. **File-First Visual Review (Cross-Family Gate)**
   - Once Tier 1 has 0 errors, call `deck_check({ mode: "check", includeVisualBundle: true, authorModelFamily })`.
   - This writes annotated PNGs + SVG shape-ID overlays to disk and returns a revision-bound `visualReviewBundle` (`bundleId`, `deckRevision`, `rubric`, `images`, `recommendedReviewerFamilies`).
   - Hand the rendered image paths and rubric to an **independent reviewer from a different model family** (e.g. OpenAI/Codex reviews Claude/Gemini output; Claude reviews Gemini/OpenAI output). Never self-approve.
   - Record the reviewer's binary rubric scores via `deck_check({ mode: "submitVerdict", verdict: { bundleId, deckRevision, authorModelFamily, reviewerModelFamily, criteria } })`.
   - Any edit invalidates prior verdicts automatically — re-render and re-verify touched slides after fixes until `gateStatus === "PASS"`.

---

## Design & Hygiene Rules

- **Margins:** Keep all content inside `>=36pt` (`0.5"`) from slide edges (`compose` defaults to `48pt`).
- **Typography floor:** Never use body text below `14pt`. Maintain clear visual hierarchy (title `28-40pt`, card headings `16-18pt`, body `14-16pt`).
- **Contrast:** Keep body text `>=4.5:1` and large/bold headings `>=3.0:1` against their actual rendered surface.
- **No full-bleed cover shapes:** Never place an opaque rectangle covering `>=90%` of the slide canvas — use `setBackground` instead.
- **Keep context lean:** Always prefer file-path `deck_render()` over `inline: true`; inspect only the slides you need.
