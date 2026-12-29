# Architecture

## Design goals

1. **Native shapes, not pictures.** think-cell's key trick is that its charts are
   real PowerPoint objects users can tweak. Office.js can't build think-cell's
   deep COM integration, but it *can* create geometric shapes, lines and text
   boxes with exact positions — so we lay charts out ourselves and emit shapes.
2. **A pure layout core.** Everything hard (stacking, scales, label fitting,
   decorations) lives in `src/core` with zero Office.js imports. It runs in
   Node for unit tests, in the browser for the preview, and inside PowerPoint
   for insertion — one code path for all three.
3. **Renderer-agnostic scene graph.** Layouts emit `rect | line | text |
   ellipse | wedge | chevron | arrowhead | polygon | symbol` nodes in points
   (PowerPoint's native unit, 1pt = 1/72"). Renderers are dumb: SVG maps
   1pt→1px; Office.js maps nodes to shapes 1:1 (pies as triangle fans,
   polygons as outline segments); the skill's PptxgenJS renderer gets exact
   pie geometry and real filled polygons.

## Data flow

```
ChartConfig (kind, data, decorations, style)
        │  buildChart()                        src/core/chart.ts
        ▼
layout (per kind)                              src/core/layout/*.ts
  · computeFrame()  — reserve margins for title/totals/axis/series labels
  · categorySlots() — think-cell's 2:1 column:gap rhythm
  · valueScale()    — nice-tick linear scale spanning zero
  · emit segment rects + labels + chrome
  · return LayoutAnchors (column tops, centers, totals, baseline)
        │
        ▼
decorationNodes()                              src/core/decor.ts
  · CAGR arrow, difference arrow, value line — computed from anchors,
    identical across chart kinds
        │
        ▼
Scene { nodes: SceneNode[] }                   src/core/scene.ts
        │                  │                       │
        ▼                  ▼                       ▼
sceneToSvg()       insertSceneIntoSlide()   buildDeckBase64()
src/render/svg.ts  src/render/insert-chart.ts src/render/pptx-deck.ts
                   (shape by shape,         (a whole .pptx, handed
                    live add-in)             over in one host call)
```

The third path exists because the second cannot be made reliable on
PowerPoint for the web: drawing a deck shape by shape means hundreds of
queued commands, and the host may drop an add, stall a sync past any
timeout, or refuse a group at any of them (`docs/OFFICE_JS_LOST_ADDS.md`).
A generated file has one call to lose, and carries its own grouping and
tags — `src/render/ooxml.ts` injects those, since pptxgenjs can write
neither. It reuses `skill/scripts/pptx-paint.mjs`, the same painter the
headless skill renderer uses, so the add-in's file output and the skill's
cannot drift apart.

## think-cell behaviors replicated

- **Segment labels** are centered in their segment, hidden when the segment is
  shorter than ~1.25× the font size or narrower than the label, and switch
  between black/white ink by background luminance (`contrastInk`).
- **Chart-wide label precision**: decimals are resolved once per chart from the
  data's magnitude (`resolveFormat`), with none where every value is whole, so "+14" never sits next to "+9.0".
- **Waterfall semantics**: a single series of deltas builds a running total;
  `e` cells draw a bar from the baseline to the running total; consecutive bar
  levels are joined with dashed connectors; floating deltas get signed labels,
  base/total bars don't.
- **Series labels** sit to the right of the last column at segment midpoints and
  are greedily pushed apart (then clamped) so they never overlap — think-cell's
  placement, simplified.
- **Decorations from anchors**: CAGR/difference arrows and value lines only need
  `columnTop/columnValue/categoryX`, so every upright chart type with a value
  axis gets them for free. A sideways chart and the kinds without one
  (`DECORLESS_KINDS` in `chart.ts`) skip that stage.

## Office.js constraints that shaped the design

| Constraint | Consequence |
|---|---|
| No freeform/path shapes | Arrowheads are triangles, which need rotation (PowerPointApi 1.10, the manifest's floor). The code still omits and traces an arrowhead on a host that lacks it, as it did when the floor was lower; the manifest no longer admits such a host |
| No line arrowhead properties in `ShapeLineFormat` | Same — arrowheads are separate shapes |
| `addGroup` needs PowerPointApi 1.8 | Where the host refuses the group (hosts below 1.8 are no longer admitted by the manifest), the chart stays ungrouped with every part tagged instead |
| No native chart-object API in PowerPoint Office.js | Exactly why we draw shapes — also what makes output editable |
| Shape units are points | The whole engine works in points end-to-end |
| Area fills can't be arbitrary polygons | Stacked areas are approximated with thin vertical slabs |

## Testing strategy

- `npm test` — vitest over the pure core: scale math, stacking invariants,
  waterfall running totals, Mekko width proportionality, CAGR/difference labels,
  and a smoke test that every sample builds inside its frame.
- Demo gallery (`index.html`) — renders every chart kind through the same engine
  for visual review; screenshot it in CI with Playwright if desired.
- The Office.js renderer is not thin: `src/render/` is some tens of thousands of lines in
  dozens of modules (`powerpoint.ts` is only the façade that re-exports them:
  shape drawing, grouping, config tags, the in-place update, deck scanning,
  host deadlines and repair). It still decides nothing about layout — it takes
  a scene — and the Node tests drive it against a fake host
  (`test/helpers/office-host.ts`), so the layout logic is covered there and the
  host's behaviour needs a real PowerPoint to confirm.

## Status

The roadmap this document originally carried is complete — scatter/bubble
with greedy label placement, Gantt, agenda, butterfly, combo, the Excel
companion add-in (range → config JSON, the feasible substitute for live
links), and everything after it (see the README feature table and CLAUDE.md
for the current state and the explicit out-of-scope list).
