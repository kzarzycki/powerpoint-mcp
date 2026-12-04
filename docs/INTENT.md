# Intent: powerpoint-mcp redesign from first principles

This is the intent the redesign is built against. It says what the product is for, what "done" means, and which design questions are still open. The architecture spec, epics and stories come after it and must trace back to it.

## What stays the same

The function: let agent harnesses (Claude Code, Antigravity/agy, Codex) work on a PowerPoint deck efficiently, and build presentations that are excellent both technically and visually. Around that, give them a solid production process: build, render, check, fix, with visual review and review by a second model family.

## Why rethink it now

- The code, the skill and the roadmap were designed for an older generation of models, harnesses, MCP and Office.js. Each of those moved; the design did not.
- The previous roadmap (epics [#125](https://github.com/kzarzycki/powerpoint-mcp/issues/125) to [#151](https://github.com/kzarzycki/powerpoint-mcp/issues/151)) assumed small increments on the current 26-tool surface. Only the M0 bridge fixes landed ([#166](https://github.com/kzarzycki/powerpoint-mcp/pull/166) to [#170](https://github.com/kzarzycki/powerpoint-mcp/pull/170)); the rest has been idle since September.
- Real use shows the same problems over and over ([docs/feedback/session-analysis-2026-07.md](feedback/session-analysis-2026-07.md), 39 sessions):
  - the bridge drops with no recovery, and the error doesn't say which layer failed (8 sessions);
  - agents fall back to hand-written Office.js for every shape, move and reorder, and guess the API wrong (10 sessions);
  - token hunger: `inspect_layouts` costs 10K+ tokens, one `read_slide_zip` returned 1M characters, one session had 100K tokens gone before real work;
  - quality lives in a 432-line skill as prose, so nothing stops a bad slide from being called done;
  - deck-level edits (hide slide, sections, theme) report success and are silently dropped.
- Today it does not start at all from a Claude Code session:
  - the installed `powerpoint-bridge` plugin (an old v0.1.0 upload) runs `node server/index.ts` but ships no `node_modules`, so it dies with `ERR_MODULE_NOT_FOUND: @modelcontextprotocol/sdk`;
  - the repo's `powerpoint-mcp` entry points at `http://localhost:3001/mcp`, which only exists when the installed plugin's SessionStart hook has started the server, so a source checkout gets `ECONNREFUSED`.
  Install and startup are part of the product, not an afterthought.

## What "done" means

1. **It works the first time.** One install step per harness (Claude Code, agy, Codex). When something is wrong, one call tells the agent which layer failed (server, add-in, PowerPoint, deck) and what fixes it.
2. **It is cheap to use.** Tool input and output tokens for the same task drop sharply against today's version. We measure a baseline on a fixed benchmark (for example: build a 10-slide deck from an outline, then revise 3 slides) before setting the budget, so the target is a measured number, not a guess. Reading deck state costs a few lines per slide; screenshots go to a file unless the agent asks for the image.
3. **The output is excellent.** A finished deck passes deterministic checks (text overflow, overlap, bounds, contrast, fonts, brand palette) and a structured visual review. The visual reviewer is a different model family from the author, so it doesn't share the author's blind spots.
4. **There is a production process, not just tools.** Outline, build, render, check, fix, packaged as a skill plus tools that any of the three harnesses can follow.
5. **End-to-end tests prove it.** A suite builds real decks in real PowerPoint and checks the rendered result, including visually. It runs on every change, so a broken Office.js call or a broken install shows up before a user hits it.
6. **It is built through our dev process.** Specs on the [project board](https://github.com/users/kzarzycki/projects/2), the engineering loop with a cross-family verifier, and the agent-skills / project-templates conventions.

## Open design questions

These go into the cross-family design debate. Each answer lands in the architecture spec with its reason.

- **Tool surface.** Many typed tools (today's direction), or a small set: a compact deck read, a declarative "make this slide look like this" call, one scripted call against a typed deck API, render, and check? Working hypothesis: the small set is both cheaper and more capable, because one scripted call replaces many round trips.
- **Backends.** Live Office.js only, or one deck model with two backends: live PowerPoint and a `.pptx` file? A file backend lets cloud agents and CI build and check decks with no PowerPoint running; live PowerPoint stays the ground truth for how a slide really renders.
- **Rendering for checks.** PowerPoint's own slide image, LibreOffice, or both, and how far apart they are on fonts and text fit.
- **Office.js today.** Which current PowerPoint API sets remove the export-edit-reimport round trip (the cause of lost view position, [#171](https://github.com/kzarzycki/powerpoint-mcp/issues/171), and the silent deck-level drops)?
- **Startup and transport.** Can the server, the add-in connection and the certificates be set up with no manual steps, and is the WebSocket bridge still the simplest way in?
- **Hosts.** PowerPoint for Mac, PowerPoint for the web, Windows: which are in scope and which run the e2e suite.

## Not in scope

- Word and Excel ([#173](https://github.com/kzarzycki/powerpoint-mcp/issues/173)): not in this redesign. Maybe later, so the design should not rule them out.
- Google Slides and Keynote.
- Web-page style decks (Gamma/Tome): they lose fidelity on export to `.pptx`.
- Working together with Claude's own design and slides tools: not now, maybe later.

## What happens to what exists

- The current docs (`VISION.md`, `ARCHITECTURE.md`, `QUALITY-GATES.md`) and epics E00 to E17 are inputs, not commitments. After the architecture spec each one is kept, merged into a new epic, or closed as superseded, with the reason on the issue. `VISION.md`'s "no big-bang rewrite" rule no longer applies to the tool layer and skill.
- Proven parts are reused where the new design needs them: the bridge fixes from M0, the OOXML helpers, the chart builder, the PowerPoint-for-the-web e2e harness.
- [#174](https://github.com/kzarzycki/powerpoint-mcp/pull/174) (layout identity fix) is a verified bug fix on today's code and can land on its own.
