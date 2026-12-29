# Making SSF Charts accessible to Claude in PowerPoint

Research into how Claude can create and edit think-cell-style charts in users'
decks, and which integration path to build first. (Researched July 2026.)

## The landscape

Three facts from Anthropic's current product surface shape the answer:

1. **Claude for PowerPoint exists** — an official Anthropic add-in (research
   preview since Feb 2026; AppSource; Max/Team/Enterprise). It reads the slide
   master and generates **native, editable PowerPoint elements**, and — key —
   **Skills enabled in Claude settings are available inside the add-in**, as
   are **remote MCP connectors** via the sidebar.
2. **Agent Skills are the packaging mechanism** — a folder with `SKILL.md`,
   reference docs, and scripts, uploadable as a ZIP to claude.ai
   (Customize → Skills) and usable across claude.ai, Claude Code, the API
   (`skill_id` + code execution), and Claude for PowerPoint.
3. **Anthropic's own `pptx` skill** builds decks with **PptxgenJS** (from
   scratch) or **raw OOXML manipulation** (template editing) — *not*
   python-pptx — and mandates visual QA via slide thumbnails. This is exactly
   the level SSF Charts' scene graph sits at.

## Why SSF Charts is unusually well-positioned

The engine was built API-first without knowing it:

- **`ChartConfig` is pure JSON** — precisely the interface an LLM wants to
  emit. The Automation box and `.ppttc`-inspired batch CLI already consume it.
- **The scene graph is renderer-agnostic** — rects, lines, texts, wedges with
  absolute coordinates. Mapping scene → PptxgenJS shapes (or DrawingML XML) is
  mechanical, the same way the Office.js renderer works today.
- **`dist-lib/ssf-charts.js`** already exposes `buildChart`/`sampleConfig`
  headlessly for Node — the exact runtime a skill's scripts use.

## Integration options, ranked

### Option A — a **SSF Charts Agent Skill** (recommended start)

Package the engine as a custom skill (the zip `npm run skill` builds, as it is today):

```
ssf-charts/
├── SKILL.md            # triggers: waterfall, Mekko, Gantt, "consulting chart",
│                       # think-cell-style; the ChartConfig JSON schema in brief
├── reference.md        # full config reference: kinds, datasheet-row
│                       # conventions (Error, Target, Start/End, stacks…),
│                       # decorations
├── package.json        # pptxgenjs and jszip; @resvg/resvg-js optional (render: "image")
├── scripts/
│   ├── render-pptx.mjs # config JSON → .pptx with NATIVE shapes (+ pptx-paint.mjs)
│   └── render-svg.mjs  # config JSON → SVG previews (scripts/render-batch.mjs)
├── lib/ssf-charts.js   # the engine (dist-lib/ssf-charts.js)
├── LICENSE
└── examples/charts.json
```

Claude's flow: user asks for "an EBITDA bridge from this Excel" → Claude emits
`ChartConfig` JSON → runs `render-pptx.mjs` → native-shape slide, visually QA'd
via the thumbnail pattern from Anthropic's pptx skill.

**Why first:** one artifact covers *every* Claude surface — claude.ai, Claude
Code, the API, and (via settings) **Claude for PowerPoint itself**. No hosting,
no auth, private-by-default, and built from this repo's own engine.
**Nothing is missing:** the scene→pptx converter shipped as `render-pptx.mjs` (see below).

### Option B — a **remote MCP connector**

Host a small MCP server exposing `render_chart(config) → pptx/svg` (and
`list_kinds`, `sample_config`). Claude for PowerPoint and claude.ai both take
custom remote MCP connectors, so Claude-in-PowerPoint could call SSF Charts
live. Cloudflare Workers would host `dist-lib` trivially.
**Cost:** hosting + auth + connector review friction. **When:** after A, if
team-wide distribution (vs per-user skill upload) matters.

### Option C — **Claude inside the SSF Charts pane**

A "Describe your chart…" box in our task pane calling the Claude API
(`claude-sonnet-5`, tool-forced to emit `ChartConfig`), rendering instantly via
the existing preview → Insert. Great demo, but every user needs an API key (or
we need a proxy service), and it only reaches people who installed SSF Charts.
**When:** as a showcase feature once A exists.

### Option D — the manual bridge (works today)

Ask any Claude to output SSF Charts `ChartConfig` JSON (paste `reference.md`
as context) → paste into the pane's **Automation → Import**. Zero new code —
this is the fallback and the testing path for A.

## Status: Option A is built

The skill lives in `skill/` (SKILL.md, reference.md, `scripts/render-pptx.mjs`).
`npm run skill` assembles and zips it to `skill-dist/ssf-charts.zip`;
upload at claude.ai → Customize → Skills, and it becomes available in Claude
for PowerPoint too. The pptx renderer emits native shapes; a pie or doughnut
wedge is **custom geometry** (`custGeom`, a sampled outline of the sector)
without adjust handles: the `pie` preset takes two independently normalised
angles and draws the wrong wedge for any slice that crosses 3 o'clock, so the
renderer does not use it (a full turn is an ellipse). Validated end-to-end with python-pptx.

## What remains

Option A shipped and is kept current automatically: CI rebuilds the zip on
every merge that passes its tests (rolling `skill-latest` release) and the lockstep tests keep its
docs in sync with the engine. Options B (remote MCP connector, for org-wide
distribution without per-user skill uploads) and C (Claude-in-the-pane NL
authoring) stay on the shelf until there is a concrete need; D (paste JSON
into Automation → Import) works today as the zero-setup fallback.

## Sources

- [Use Claude for PowerPoint — Claude Help Center](https://support.claude.com/en/articles/13521390-use-claude-for-powerpoint)
- [Use skills in Claude — Claude Help Center](https://support.claude.com/en/articles/12512180-use-skills-in-claude)
- [Claude for Microsoft 365 with third-party platforms](https://support.claude.com/en/articles/13945233-use-claude-for-microsoft-365-with-third-party-platforms)
- [Agent Skills quickstart — Claude Platform Docs](https://platform.claude.com/docs/en/agents-and-tools/agent-skills/quickstart)
- [anthropics/skills — pptx skill](https://github.com/anthropics/skills/blob/main/skills/pptx/SKILL.md)
- [Claude by Anthropic for PowerPoint — Microsoft AppSource](https://marketplace.microsoft.com/en-us/product/office/wa200010001)
- Reviews/analyses: [Plus AI](https://plusai.com/blog/in-depth-review-of-claude-for-powerpoint/), [MindStudio](https://www.mindstudio.ai/blog/claude-powerpoint-add-in-beta-capabilities), [prezent.ai](https://www.prezent.ai/blog/claude-for-powerpoint)
