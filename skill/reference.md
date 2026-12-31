# ChartConfig reference

Everything the SSF Charts engine accepts. All lengths in points (1pt = 1/72").

```ts
{
  kind: "stacked" | "clustered" | "stacked100" | "waterfall" | "mekko"
      | "line" | "area" | "butterfly" | "scatter" | "bubble" | "gantt"
      | "combo" | "pie" | "doughnut" | "boxplot" | "radar" | "heatmap"
      | "tilemap" | "cascade" | "funnel" | "waffle" | "treemap"
      | "sunburst" | "violin" | "candlestick",   // required, spelled exactly (lower case); the scripts refuse
                                          // any other word or a missing kind, naming the nearest one ("agenda" is a slide)
                                          // other word options and true/false are read in any capitals, also as text; an unknown
                                          // word is an option not given
  width?: 480, height?: 300,          // frame size in pt; a slide is 960 x 540, and render-pptx and render-svg fit a
                                      // larger chart to it (any size is clamped to 7199)
  title?: string,
  horizontal?: boolean,               // rotate columns/waterfall/mekko/boxplot/combo into bars/rows;
                                      // also line/area → a "profile chart" (categories down, values right).
                                      // A horizontal chart draws no cagr, difference, valueLines, grandTotal,
                                      // variance or callouts, and no axisBreak or logScale, and says nothing
  data: {
    categories: string[],             // column headers (x categories / activities / points)
    series: [{
      name: string,
      values: (number | null)[],      // one per category; null = blank; "10" (plain numeric string) reads as 10;
                                      // "35%", "1,234", "€5" and objects are blank too: the scripts count them on stderr,
                                      // and a chart with no readable value at all is refused
                                      // pie/doughnut: only positive cells are slices; a negative one is dropped
                                      // from the shares and the doughnut hole total
      color?: "#rrggbb",              // per-series override (column family, line, area, combo, mekko,
                                      // butterfly, boxplot, violin, radar, tilemap hue, waterfall
                                      // increase colour; NOT pie/funnel/cascade/waffle/treemap/
                                      // sunburst/heatmap/scatter/bubble/gantt/candlestick)
      colors?: ("#rrggbb"|null)[],    // per-CELL override: highlight one segment/point/slice
                                      // (column family, line, combo, pie, doughnut, cascade, funnel,
                                      // waffle, mekko, butterfly, boxplot ungrouped, violin, tilemap,
                                      // flat treemap/sunburst; radar only as `radar.bars` with ONE series; NOT area/radar polygon/waterfall/scatter/bubble/
                                      // gantt/heatmap/candlestick)
      pattern?: "diagonal"|"crosshatch"|"dots"|"horizontal",
                                      // only stacked, clustered, stacked100, combo: hatch over the fill (SVG/preview; solid in PPT output)
      type?: "column" | "line" | "marker",  // combo: "column" (default) stays a column (with no "line" or "marker" series, the last one is the line); "line" draws it over the columns as a line, "marker" as
                                      // bare unconnected points ("marker") — a per-category
                                      // benchmark/target/consensus, where a line would imply the
                                      // values interpolate. A marker series shares the overlay
                                      // scale, so it only means what it looks like on the columns'
                                      // own scale: not with secondaryAxis or lineAxes:"independent",
                                      // and pareto keeps only the first bar series + the cumulative line.
      stack?: number,                 // clustered-stacked: stack group index
      scenario?: "AC"|"PY"|"PL"|"BU"|"FC"  // IBCS notation (column family): the fill encodes the
                                      // data's nature — AC solid, PY lighter, PL/BU outlined/hollow,
                                      // FC hatched (hatched in SVG; a tint with an edge in PowerPoint);
                                      // the code is appended to the legend/label. Set the
                                      // same `color` on each scenario series for the single-hue look.
                                      // The dot, lollipop and range bar styles draw solid dots: there
                                      // only the code after the name tells the scenarios apart.
    }],
    hundredPercent?: (number|null)[], // "100%=" row: denominators for 100% charts
    xExtent?: (number|null)[],        // "X extent" row: Mekko-with-units widths
    dates?: true                      // set when values are days-since-epoch (Gantt)
  },
  decorations?: {
    segmentLabels?: boolean,          // default true; not on area, radar, waffle, violin, candlestick; a column segment too small for its label hides it, a line's point labels do not (they step aside)
    seriesLabels?: boolean,           // default true (right of last column / legend)
    totals?: boolean,                 // only stacked, clustered, waterfall, combo: column totals (one per stack on a clustered-stacked chart, sideways too)
    grandTotal?: boolean,             // sum of all category totals, top-right (only stacked, clustered, combo)
    variance?: { actual: number, reference: number, mode?: "absolute"|"percent", goodIsUp?: boolean },
                                      // only stacked, clustered, stacked100, combo: IBCS variance tier below the columns: signed Δ (or Δ%) of the
                                      // actual series vs a reference (plan/PY), green favourable / red not
    categoryAxis?: boolean,           // default true
    valueAxis?: boolean | "datamarks", gridlines?: boolean,  // default false;
                                      // "datamarks" = Tufte ticks-only axis, no line; also sideways and on a butterfly.
                                      // A mekko (or a combo on mekko columns) and a line drawn as slope, bump or
                                      // sparkline have no value axis: these settings do nothing there
    tickMode?: "nice" | "data",       // datamarks at round values or at the two ends of the scale
    tightLabelPriority?: "columns" | "line",  // combo: on a frame too small for both rows of
                                      // value labels, which survives. "columns" (default) keeps
                                      // the totals, "line" keeps the point labels. Only labels
                                      // still colliding after de-collision are dropped, so a
                                      // chart with room keeps both.
    gridShape?: "polygon" | "circle", // radar grid web (default polygon)
    fillOpacity?: number,             // radar series fill (default 0.25 for a single series, 0.18 for several;
                                      // a stacked radar defaults to 0.55)
    labelContent?: ("value"|"percent"|"series"|"category")[],  // read by columns, line, combo, mekko, pie, doughnut, scatter, bubble, waterfall, butterfly, funnel; ignored by area, gantt, boxplot, radar, heatmap, tilemap, cascade, waffle, treemap, sunburst, violin, candlestick. A combo's line points read it too ("percent" alone: they keep their value). A scatter/bubble "value" is `(x, y)`, joined by `; ` instead of `, ` when the locale's decimal mark is a comma
    cagr?: { from: number, to: number, series?: number },        // category indices; only stacked, clustered, stacked100, waterfall, mekko, line, area, combo, boxplot, violin, candlestick
    difference?: { from, to, percent?, series?, fromValueLine? },  // kinds as `cagr`; the change in percent (an amount from a start of zero or less); percent: false prints it as a number
    valueLines?: ({mode:"mean"} | {mode:"value", value:number})[],  // the mean of one number per category (a combo's: of its columns)
                                      // drawn by stacked, clustered, waterfall, line, area, combo, boxplot,
                                      // violin, candlestick; the other kinds (100% stacked, Marimekko,
                                      // scatter, pie ...) draw none, and say nothing
    connectors?: boolean,             // only stacked, stacked100, combo: lines joining stacked-segment boundaries between columns
    callouts?: [{ text, category, series?, dx?, dy? }],  // speech-bubble comments on a value
                                      // butterfly, scatter, bubble, gantt, pie, doughnut, radar, heatmap,
                                      // tilemap, cascade, funnel and waffle draw none, and say nothing
                                      // `series` (cagr / difference / callouts / variance) indexes
                                      // data.series as written, Error / Target rows counted; `difference.series`
                                      // is read on stacked, clustered, stacked100, mekko, line, area and combo. A blank
                                      // end draws no arrow, and the mean skips blank categories
                                      // (on a waterfall also an empty step, a spacer and, for
                                      // the mean, an "of which" column).
    bands?: [{ axis:"x"|"y", from, to, color?, label? }], // shaded background region
                                      // (y = value range; x = category indices;
                                      //  scatter/bubble: both axes in value units).
                                      // y bands: the value-line kinds, scatter and bubble; x bands: those
                                      // and 100% stacked and Marimekko; kinds with no axes (pie, radar,
                                      // gantt ...) draw none
    hundredPercentNote?: boolean,     // "100% = N" note (pie/doughnut; stacked100 where every column has the same total)
    forecastFrom?: number,            // line: dashed segments + hollow markers from this index
    barStyle?: "bar"|"lollipop"|"dot"|"range",  // clustered: stems+dots / dots / dumbbell
    fillBetween?: [number, number],   // line: shade the gap between two series (plan vs actual),
                                      // counted among the lines drawn (no Error, Target or Band rows)
    stepped?: "before"|"after"|"center",  // line/area: staircase segments (jump at start / end / midpoint)
    smooth?: boolean,                 // line: smooth Catmull-Rom curves (sampled polyline)
    bridgeGaps?: boolean,             // line, and a combo's lines: connect straight across null points instead of breaking
    slope?: boolean,                  // line: slope-chart mode — end rails + "Name value" labels, no axis
    bump?: boolean,                   // line: bump chart — ranks on an inverted axis, thick lines, end names
    sparkline?: boolean,              // line/area: word-sized trend, no chrome, min/max/last dots (pair with multiples)
    trajectory?: boolean,             // scatter/bubble: connect points in row order with a direction trail
    summaryBars?: boolean,            // gantt: summary bar on section rows (spans children min→max)
    criticalPath?: boolean,           // gantt: red-outline the "After"-dependency chain that ends last + its arrows
    radarBand?: boolean,              // radar: shade the peer min–max envelope, draw last series on top
    quadrants?: { x, y, labels? }     // scatter, bubble: 4 tinted zones + corner labels at one crossing
    marginals?: "x"|"y"|"both",       // scatter/bubble: distribution histograms in a top/right gutter
                                      // (bins subdivide the axis ticks, so every tick is a bin edge;
                                      //  the plot shrinks; dropped if that would leave too little)
  },
  footnote?: string,                  // source line, bottom-left ("Source: …, 2024")
  pie?: { explode?: number[],         // slice indices offset radially to highlight (not on a semi gauge)
          breakout?: number[],        // pie only: collapse these categories (and one already called Other) into one "Other"
                                      // slice detailed in a stacked bar beside the pie (bar-of-pie)
          semi?: boolean,             // doughnut only: 180° semi-circle gauge (scorecard)
          variableRadius?: boolean }, // pie: angle = 1st series, radius = a "Radius" row / 2nd series
  waterfall?: { totalIndices?: number[],   // categories drawn as cumulative totals (the "e" cell)
                spacerIndices?: number[],  // blank gap columns; the running total carries across
                detailGroups?: [{ of: number, indices: number[] }] }, // of: a column before its members; any other is ignored
                                      // "of which": `indices` decompose column `of`'s delta as a
                                      // sub-bridge from that column's own base. Off the chain — they
                                      // carry no running total, so every downstream total is
                                      // unaffected — and the dashed connector steps over the group.
                                      // The parent is named, never inferred. A group that does not
                                      // sum to the parent's delta renders as authored.
  pareto?: boolean,                   // clustered/combo: sort desc + cumulative-% line (80/20 view)
  scatter?: { spread?: "x"|"y",       // scatter/bubble: nudge markers along ONE axis to relieve overlap;
                                      // the other axis stays exact. The cap is printed in the footnote.
                                      // Ignored under decorations.quadrants (a nudge must not move a
                                      // point across a quadrant line). No free 2D repulsion: it would
                                      // corrupt both of a marker's readings at once.
              spreadLimit?: number,   // hard cap, in DATA UNITS of the spread axis (default 2% of its
                                      // tick range, max 10%)
              markers?: ("circle"|"square"|"diamond"|"triangle"|"plus")[],
                                      // point shape per Group row, cycled like the palette; the legend
                                      // draws the shapes. Off => every point a circle. Shape is a
                                      // channel colour cannot carry: it survives greyscale printing and
                                      // red-green colour blindness. Area is equalised across shapes, so
                                      // a bubble's "area proportional to Size" still holds.
              trendDegree?: number },  // Trend row fit: 1 linear (default) … 4 quartic; a polynomial
                                      // above 1 draws as a sampled curve, clamped to points−2 and distinct x−2 (then the straight fit), R² stated
  multiples?: { columns?: number },   // `true` for the defaults; small multiples: one single-series panel per series,
                                      // shared value scale (stacked/clustered/line/area/waterfall/radar)
  boxplot?: { whiskers?: "tukey"|"minmax", quartileMethod?: "exclusive"|"inclusive",
              showMean?: boolean, iqrMultiplier?: number,
              jitter?: boolean,       // overlay raw observations as jittered dots (raw-sample mode)
              notch?: boolean,        // notch each box at the median CI (raw-sample mode)
              meanSd?: boolean },     // box = mean±SD, centre = mean, whiskers = mean±2SD (raw-sample mode)
  map?: "us" | "eu" | "europe" | "world",   // tilemap layout (us/eu/europe are auto-detected if omitted; world never is)
  tilemap?: { shape?: "square"|"hex",       // hexagonal tiles (offset rows) instead of squares
              glyph?: "bars" },   // mini bar chart per region from a multi-series datasheet
  heatmap?: { color?, negativeColor?, mode?: "sequential"|"diverging"|"auto",
              totals?: "row"|"column"|"both",    // marginal sum strips
              calendar?: boolean,     // weekday × week grid for a daily date series
              sizeEncode?: boolean,   // cell area encodes |value| (corrplot style); colour = signed value.
                                      // A calendar takes no notice of totals, sizeEncode and cluster
              cluster?: boolean,      // reorder rows by similarity + draw a dendrogram (3 to 64 rows, at least 2 columns)
              symbols?: "sign" },     // mark each cell +/− for readers who cannot use the colour. A
                                      // diverging scale says "which way" in hue alone, and greyscale
                                      // printing collapses its strongest + and − to the same tone.
                                      // Only where a cell has no value label (the label already prints
                                      // the sign) — so it matters most under sizeEncode and on calendar
                                      // heatmaps, neither of which draws labels. Exactly-zero gets no
                                      // mark (no sign to state). Inert on one-signed data.
  otherBucket?: { max?: number },     // column family: collapse the long tail into one "Other" (at most max series, Other included;
                                      // default 5, never below 2)
  gantt?: { lanes?: "owner",          // regroup tasks under one header per owner (see Gantt below)
            workdays?: boolean | number[] },  // working-day timeline: non-working days skipped
  labels?: { other?: string,          // text for the engine's own labels, e.g. a translated "Other"
             cumulative?: string },   // and the Pareto line's "Cumulative %"
  butterfly?: { split?: number },     // butterfly: series on the left flank (rest stack right)
  radar?: { perSpoke?: boolean,       // radar: normalise each spoke to its own max (mixed KPI units)
            bars?: boolean,           // radial bar chart / coxcomb: category wedges, radius = value (stacks)
            stacked?: boolean },      // stacked radar: series stack cumulatively along each spoke
  combo?: { columns?: "stacked"|"clustered"|"stacked100"|"waterfall"|"mekko"|"area",  // base under the lines
            lineAxes?: "shared"|"independent" },  // "independent": each line its own scale + labels
  // (waterfall? is documented once above, with detailGroups)
  scale?: { min?: number, max?: number },   // stacked, clustered, waterfall, line, area, combo, boxplot, radar, violin and candlestick: pin the value axis; not used where the data cannot be drawn on it, which the scripts note; not read by `radar.perSpoke`, a bump chart or a combo over `stacked100` or `mekko` columns, and `radar.bars` reads only `max`
  axisBreak?: { from: number, to: number }, // only stacked, clustered, waterfall, combo: compress an out-of-scale range; ignored when horizontal is true or the axis is logarithmic
  logScale?: boolean,                       // clustered, line, and combo with columns "clustered" (a `pareto` only with `combo: {columns: "clustered"}`, or split by `multiples`); positive data; ignored when horizontal is true
  gapWidth?: number,                        // stacked, clustered, 100% and combo: Excel gap width 0–500 (% of column width; default 50)
  overlap?: number,                         // clustered: Excel bar overlap −100…100 (default 0 = edge to edge)
  valueAxisTitle?: string,                  // kinds as `cagr`: units label, e.g. "€m"
  segmentOrder?: "sheet"|"reverse"|"ascending"|"descending", // only stacked, clustered, stacked100, combo, mekko, area
  categorySort?: "ascending"|"descending",  // by column total; a pie/doughnut by its slices, the first series; a mekko by its widths, the positive cells (stacked, clustered, 100%, mekko, pie, doughnut and butterfly only)
  secondaryAxis?: boolean,                  // combo: right-hand axis for line series
  labelOffsets?: { [nodeName]: {dx, dy} },  // manual label nudges, plate, leader and legend colour follow; the category in a name is its place as drawn, after any sort
  numberFormat?: { decimals?: number|"auto", // auto: none where every value is whole; else by the largest value: one under 10, none from 10 up, more under 1
                   suffix?: string,   // suffix: 60 characters at most, a category or series name 300, any other text 2,000, and 40 lines; the rest is cut ("…")
                   forceSign?: boolean, locale?: "de-DE"|...,
                   grouping?: boolean },   // false: no thousands separator (years on a scatter's x axis: 2015, not 2,015). Default true
  style?: { palette?: string[], fontSize?, negative?, neutral?,   // series ink; fontSize is clamped to 2..2000pt
            text?, mutedText?, axis?, gridline?, background? },   // canvas ink; given a background, the default axis, gridline, neutral and mutedText are derived from it, `text` is not (default near-black), so a dark background needs `text`
  render?: "shapes"|"image"                 // "shapes" (default): native, editable PPT shapes.
                                            // "image": one raster picture per chart —
                                            //   sidesteps the PowerPoint-web dense-shape wall,
                                            //   but the chart is no longer editable.
                                            //   Needs @resvg/resvg-js installed.
}
```

## Special series-name conventions (the "datasheet rows")

| Row name | Effect |
|---|---|
| `100%=` | the pane's datasheet only (in a config set `data.hundredPercent`, a row of this name is an ordinary series): per-category denominator for `stacked100` (columns can stay short of 100%) |
| `X extent` | the pane's datasheet only (in a config set `data.xExtent`): Mekko-with-units: explicit column widths; a column whose width is blank or 0 is not drawn |
| `X`, `Y`, `Size`, `Group` | scatter/bubble coordinates, bubble area (a negative `Size` draws as an outline at the size of its magnitude), point colouring (1..k) |
| `Color` | scatter/bubble: numeric third variable on a sequential colour ramp (with a gradient legend); supersedes `Group` colouring |
| `X line`, `Y line` | scatter partition lines at those values |
| `Trend` | any value present → OLS trend line, labelled with its R² and p-value |
| `Start`, `End`, `Milestone` | Gantt bars & milestone markers (numbers or day values) |
| `% Complete` | Gantt: progress fill inside the bar, its colour blended toward the text colour (0-100, or 0-1 when no value in the row exceeds 1 — one unit per row) |
| `Baseline start`, `Baseline end` | Gantt: thin ghost bars showing the original plan vs actual; a row with only these is a task that has not started |
| `After` (or `Dep`, `Dependency`) | Gantt dependency: 1-based predecessor index → elbow arrow |
| `Today` | Gantt today line at the (single) value |
| `Holiday` | Gantt: shade these dates |
| `Bracket <label>` | Gantt: interval annotation spanning min→max of the row's values. A chart too low for all bracket rows leaves some out, always drawing one |
| `Column <label>` | Gantt: numeric table column beside the task labels (right-aligned, own precision; unit goes in the label) |
| `Error`, `Error+`, `Error-` | error bars at the column total / line point (clustered: the tallest bar; clustered-stacked: the tallest stack) (± or asymmetric); stacked/clustered/line/area, either orientation; a bump chart takes the rows out and draws no error bars or target marks, its axis counting ranks; a chart with no other series draws the rows as ordinary series (the lib's `carriedRowRoles(kind, names)` says what each row becomes: "error", "target", "band" or null) |
| `Target` | read by stacked/clustered/line/area/waterfall (a bump chart draws no target marks or error bars; in any other kind it is an ordinary series): bullet tick across each column or bar (set `horizontal: true` for a conventional bullet graph — `decorations.bands` follow); a total or point label the tick would strike stands above it, and a bar's own number moves off it into the longer part of its bar or past the end of a short one; on waterfalls also a gap-to-target segment (hatched in SVG, grey with an edge in PowerPoint) + label |
| `Band low`, `Band high` | plain line charts only (no slope, bump or sparkline), and both rows are needed: shaded confidence/uncertainty ribbon (the rows never draw as lines; on an area, slope or bump chart, a sparkline, or one row alone, they draw nothing) |
| `Min`, `Q1`, `Median`, `Q3`, `Max` | boxplot five-number summary (whiskers to Min/Max, think-cell style); suffix "\| group" ("Min \| 2024") for side-by-side grouped boxes; the mean line, arrows and callouts read the group with the highest median |
| `Mean` | boxplot mean marker (×) |
| `Open`, `High`, `Low`, `Close` | candlestick OHLC prices per period (category) |
| `Outlier <n>` | boxplot: extra outlier dots in precomputed mode |

A series called `Error`, `Error+`, `Error-` or `Target` beside other series is read as the row above, in the kinds that read it
(stacked, clustered, line, area; `Target` in waterfalls too), so it does not appear as a series: name a series of your own
otherwise (for example `Errors`).

`gantt: { lanes?: "owner" }` — regroup tasks under one synthesised header per
Owner (the middle part of an `Activity | Owner | Remark` category). Opt-in: a
plan's row order is the plan, so nothing regroups on its own. A stable
partition rather than a sort — rows keep their order inside a lane, unowned
tasks stay together at the end under a header of their own (`Other`; a
localised word goes in `labels: { other }`), so they are never read as the last
owner's tasks or counted by that owner's summary bar — and `After` is
renumbered so the dependency arrows still join the same tasks.

`gantt: { workdays?: boolean | number[] }` — working-day timeline: non-working
days collapse to zero width so a bar's length reads as working days, not
elapsed days (Mon→Mon = 5 units, not 7). `true` = Mon–Fri; an array of ISO
weekday numbers (1=Mon … 7=Sun) sets a custom week, e.g. `[7,1,2,3,4]` for
Sun–Thu; an entry that is no such number is ignored, and a list with none is
the same as leaving `workdays` out. `Holiday` rows drop out of the scale too, and weekend/holiday shading
switches off with it. Calendar timelines only; a no-op on a numeric one.

Gantt category conventions: `"Activity | Owner | Remark"` adds responsible and
remark columns; a leading `">"` indents; a category with no Start/End/Milestone
renders as a bold section-header band.

**Dates**: for Gantt rows, pass days-since-epoch numbers and set `data.dates:
true` (compute as `Math.round(Date.parse("2026-01-15")/86400000)`), or write ISO
strings (`"2026-01-15"`) in the `Start`, `End`, `Milestone`, `Today`, `Holiday`,
`Baseline Start`/`Baseline End` and `Bracket` rows: the engine itself parses them
and sets `data.dates`, whether the config comes from the datasheet, the skill or
hand-written JSON. Calendar timelines pick weeks (with
weekend shading), months, quarters or years by span automatically.

**Waterfall semantics**: values are deltas; `waterfall.totalIndices` lists
categories drawn from the baseline to the running total (think-cell's `e`); a
total with nothing before it (index 0, or after blank columns) has nothing to
sum, so a value given there is the opening level, drawn as a total column.
Multiple series → stacked waterfall (contributions stack per column); a legend row on top names the series (the total bars have no entry) unless `decorations.seriesLabels` is false.

**Clustered-stacked**: give series `stack: 0`, `stack: 1`, … — same index
stacks together, in any order of the series; different indices sit side by side per category (a `stacked100` chart stays one column). The axis,
the mean line, CAGR and difference arrows, error bars and an un-named callout
all speak of the tallest stack.

**Boxplot without summary rows**: a group (the rows sharing a `| group`
suffix, or all of them) is read as a five-number summary only when it has all
five of `Min`/`Q1`/`Median`/`Q3`/`Max`. Otherwise every series row in it is a
raw observation — quartiles are computed (exclusive method) and whiskers use
Tukey 1.5×IQR fences with outliers drawn as dots — so a person called Max, or
quarterly samples named `Q1`…`Q4`, stay observations.

**Funnel**: one series of stage values (order ascending for a pyramid);
centred bands with width ∝ value, conversion % vs the previous stage in
the gaps, stage names on the left.

**Waffle**: a 10×10 unit grid (1 cell = 1%), filling from the bottom-left.
Categories are the parts (pie semantics, first series); shares round to
whole cells by largest remainder and unassigned cells stay grey. The
denominator is `data.hundredPercent` (the pane's `100%=` row) when present, else the value sum — except a
single category ≤ 100 with no denominator, which reads as a literal
percentage (`68` → 68 cells + a big "68%" beside the grid).

**Stepped line/area** (`decorations.stepped`): draw values as a staircase
instead of sloped segments — `"after"` holds each value then jumps at the
next category (HV), `"before"` jumps immediately (VH), `"center"` steps at
the midpoint (HVH). Works for `line` and `area`; area fills follow the steps,
and the end value that no interval holds is drawn for half a category.

**Area with negative values**: `area` charts stack positives above the zero
baseline and negatives below it, so a series that goes negative (e.g. net
income over time) dips under the axis instead of being clamped to 0.

**Scatter/bubble trajectory** (`decorations.trajectory`): connects the points
in datasheet (row) order with a trail and a direction arrowhead at each
segment midpoint — a Gapminder-style path of one entity through the X/Y
space over time. Order the categories chronologically.

**Scatter/bubble continuous colour** (a `Color` row): maps each point's numeric
value onto a sequential colour ramp and swaps the group chip legend for a
gradient legend with min/max labels. Encodes a third variable (or a fourth,
on bubbles alongside `Size`). Supersedes `Group` colouring when both exist.

**Smoothed lines** (`decorations.smooth`): draws smooth Catmull-Rom curves
through the points instead of straight segments (sampled to a dense polyline
since the renderers have no freeform paths). Ignored when `stepped` is set.

**Waterfall spacers** (`waterfall.spacerIndices`): blank categories that draw
no bar and leave a gap, grouping a long bridge into sections. The running
total carries across and the dashed connector bridges the gap — give the
spacer category an empty name so no axis label shows.

**Boxplot jitter** (`boxplot.jitter`): in raw-sample mode, overlays every
observation as a deterministically jittered dot over its box, so the reader
sees the distribution and sample size behind the summary (outlier dots are
subsumed by the jittered points).

**Boxplot notch** (`boxplot.notch`): in raw-sample mode, pinches each box at
the median ± 1.57·IQR/√n confidence interval — boxes whose notches don't
overlap have significantly different medians. Precomputed boxes (no sample
size) stay rectangular.

**Mean±SD box** (`boxplot.meanSd`): in raw-sample mode, draws each box as
mean ± 1 standard deviation with the centre line at the mean and whiskers to
mean ± 2·SD — the scientific "mean and spread" summary rather than the
quartile/order-statistic one. No mean × marker (the centre line is the mean);
with `notch` as well, `meanSd` wins and the box has no notch.

**Gantt summary bars** (`decorations.summaryBars`): draws a capped summary bar
on each section-header row (a category with no Start/End/Milestone), spanning
min(start)→max(end) of the activities beneath it up to the next header.

**Gantt critical path** (`decorations.criticalPath`): over the `After`
dependency edges, finds the chain that ends last, and of two that end together the longer one (the
critical path) and highlights its bars with a red outline and its dependency
arrows in thicker red — the MS-Project convention for "the tasks that decide
the finish date". No-op without `After` rows.

**Sparklines** (`decorations.sparkline`, line/area): a compact, axis-less,
word-sized trend line with no chrome — a thin line, an optional leading label
(the title / series name), a trailing value, and dots on the min (red), max
(green) and last points. Pair with `multiples: { columns: 1 }` for a table of
sparklines, one row per series (KPI dashboards) — `multiples: {}` lays three
series side by side and four as a 2x2. Each row scales to its own values, so
rows of unlike units read side by side; pin `scale` to put them all on one. One
too small for a difference arrow beside its last value is drawn without it, and
so is one too low for a growth arrow to pass over its line.

**Radar min–max band** (`decorations.radarBand`): shades the per-spoke min–max
envelope of the peer series (all series except the last) as a band and draws
the last series prominently on top — the "peer range + us" competitive
profile. The legend collapses the peers into one "Peer range" swatch.

**Other bucket** (`otherBucket.max`): for stacked/clustered/100% charts with
many series, show at most `max` series (2 or more): the `max - 1` largest (by absolute
total) and one trailing "Other" segment that sums the rest and a series
already called "Other" — think-cell's "Move
to Other Series". No-op when there are already `max` or fewer series. Each stack of a
clustered-stacked chart is folded by itself. Small multiples ignore it.

**Calendar heatmap** (`heatmap.calendar`): a single daily series with date
categories (strings that read as dates — `2026-01-15`, `15.01.2026`, `Jan 2026`)
is laid out as a weekday (row) × week (column) grid with month labels — the
GitHub-contributions view. Give each day one value: of a day listed twice the last value is drawn. A bare day number is NOT a date here, `data.dates`
or not (that flag belongs to Gantt rows; the heatmap never reads it), so it
falls back to the plain matrix layout — as does any set with a category that
is not a date, or whose dates are more than 4096 weeks (78 years) apart (a
mistyped year), with no warning. Only the first series is drawn, and the colour
scale follows it alone.

**Butterfly stacked flanks** (`butterfly.split`): the first `split` series
stack on the left flank and the rest stack on the right (a legend replaces the
two headers; it wraps onto more rows when the names do not fit one, and is left
out when the room for it would leave the bars no plot). Omit for the classic
two-series butterfly (series 0 vs series 1).

**Radar per-spoke scales** (`radar.perSpoke`): normalise each spoke to its own
maximum so spokes carrying different KPI units become comparable in shape; the
shared numeric ticks give way to unlabelled rings at a quarter, half, three quarters and the full scale
(a spoke with a negative value starts at its lowest value, not at 0). Radar bars
and a stacked radar ignore `perSpoke` and share one scale.

**Radial bar chart / coxcomb** (`radar.bars`): instead of connecting the spokes
into a polygon, draw each category as an equal-angle wedge whose radius encodes
its value (a Nightingale rose), from a small inner hole with concentric value
rings. A single series colours bars by category; multiple series stack outward
within each sector.

**Stacked radar** (`radar.stacked`): series stack cumulatively along each spoke
(part-to-whole across dimensions) — nested filled bands instead of overlaid
polygons; the scale reaches the per-spoke sums.

**Variable-radius pie** (`pie.variableRadius`, or add a `Radius` datasheet row):
each slice's angle still encodes the first series while its radius encodes a
second metric — a two-variable pie: the largest value draws the full radius, zero or a blank half of it. Labels sit outside; pie only (no doughnut,
no breakout).

**Heatmap cell-size encoding** (`heatmap.sizeEncode`): each cell shrinks to a
centred square whose area encodes the value's magnitude (colour still encodes
the signed value) — near-zero cells fade to dots, strong cells fill their slot, and a blank cell is a full-size grey one.
The corrplot view for correlation / signed matrices.

**Heatmap row clustering** (`heatmap.cluster`): reorder the rows by
average-linkage similarity (Euclidean over the columns both rows have a number in) so similar rows
sit together, and draw a dendrogram in a left gutter. Needs 3 to 64 rows and at least 2 columns; otherwise the rows stay in input order, with no warning. Rows that are all alike get no tree.

**Combo stacked-area base** (`combo.columns: "area"`): the base under the line
series is a stacked area instead of columns — trend-of-mix plus a KPI line
(pair with `secondaryAxis` for a %-on-the-right line).

**Missing-data bridge** (`decorations.bridgeGaps`): line charts connect
straight across null categories instead of breaking into separate segments
(applies to straight and stepped lines, bump charts and the line series of a combo chart, not `smooth`, slope charts or sparklines).

**Floating segments**: give a stacked-column series `color: "transparent"` and
it occupies the stack without drawing — the segments above it "float" clear of
the baseline (a lightweight floating-bar / range effect).

**Combo base modes** (`combo.columns`): the column base under the lines can be
`waterfall` (a bridge with a %-of-total line over it — set `waterfall.totalIndices`)
or `mekko` (variable-width columns with an overlaid line) as well as the
stacked / clustered / 100% modes. The lines use a secondary axis (forced for
mekko / 100%, which have no shared value axis).

**Combo independent line axes** (`combo.lineAxes: "independent"`): each line
series is zoomed to its own value range and labelled at every point, so several
KPIs in unlike units read on one chart without a shared secondary axis.

**Tilemap hex tiles** (`tilemap.shape: "hex"`): draws the cartogram with
hexagonal tiles (odd rows offset, nested rows) instead of squares — filled in
SVG/pptx, outlines in the live add-in (polygons have no freeform fill there).

**Tilemap mini-glyphs** (`tilemap.glyph: "bars"`): with a multi-series
datasheet (categories = regions, series = periods), each tile draws a mini bar
chart of that region's values with a series legend, instead of a single value
colour. The legend wraps onto more rows when the names are wider than the chart,
and is left out when the room for it would cost the tiles their bars. A chart
too small for the bars is drawn as a plain map of the first series.

**100% charts with negatives**: `stacked100` no longer clamps negatives — a
negative segment renders below the zero line as its share of the (positive)
column total, so returns / adjustments stay visible.

**Semi-circle gauge** (`kind: "doughnut"` + `pie.semi: true`): a half-doughnut
scorecard — categories fill a 180° arc across the top with the total in the
open centre.

**Pareto** (`pareto: true` on a clustered/combo chart): sorts the categories by
the (first non-line) series descending and overlays a computed "Cumulative %"
line on a secondary axis — the 80/20 view; a localised name for the line goes in
`labels: { cumulative }` (the line and its axis read as percent whatever unit the bars
carry). The bars' axis ends at their total, so the line starts at the top of the first bar (upright, with no negative
bar or value line above the total, and unless `scale` or `axisBreak` is set, or `logScale` with `combo.columns: "clustered"`). A `Target` or `Error` row is never the
bar, wherever it is typed. Rewrites the chart into a combo. With `multiples` the panels
are drawn without it: no line, and the categories in the order given.

**Bump chart** (`kind: "line"` + `decorations.bump: true`): values are ranks
(1 = best) drawn on an inverted integer axis (rank 1 at the top; a ranking that
starts lower, such as 0-based, puts its lowest rank there) with thick lines,
round markers and a "Name" label at each end the line reaches — rank-over-time.
`difference` names the two ranks ("1 → 3"); `cagr` says n/a.

**Horizontal profile chart** (`kind: "line" | "area"` + `horizontal: true`):
rotates the line/area 90° — categories run down the left axis and values
extend to the right. Stacked areas stack outward to the right.

**Sunburst** (`kind: "sunburst"`): a two-ring hierarchical pie — categories
named `"Group | Item"` put groups on the inner ring and their items on the
outer ring; without `"|"` it degrades to a single-ring doughnut.

**Violin** (`kind: "violin"`): a mirrored kernel-density shape per category
from raw samples (every datasheet row is an observation, like the boxplot's
raw mode) with a median tick. The body is a filled polygon — solid in
SVG/pptx, outline-only in the live add-in.

**Candlestick** (`kind: "candlestick"`): OHLC financial bars from rows named
`Open` / `High` / `Low` / `Close`; a high–low wick carries a body from open to
close, green when the period rose and red when it fell. With neither a `High` with
a `Low` nor an `Open` with a `Close` nothing is drawn, and the script says so.

**Gap width & overlap** (`gapWidth`, `overlap`): mirror Excel's two spacing
controls for stacked, clustered, 100% and combo charts (a waterfall and a Mekko keep their own). `gapWidth` (0–500, default 50) is the gap
between columns as a percentage of column width — 0 makes them touch
(histogram look), higher makes them thinner. `overlap` (−100…100, default 0)
sets how much clustered bars within a category overlap: positive overlaps
them, negative opens a gap.

**Slope chart**: `kind: "line"` + `decorations.slope: true` with (ideally)
two categories — the before/after comparison. No value axis; vertical
rails carry the two periods and every series gets a coloured "Name value"
label at both ends (labels de-overlap automatically).

**Bar-of-pie** (`pie.breakout`): the listed category indices, and one already
called "Other", collapse into one muted "Other" slice (rotated to face 3 o'clock) and are detailed in a
stacked bar on the right with dashed connectors; detail labels show the
share of the grand total.

**Small multiples** (`multiples`): a multi-series chart becomes a grid of
single-series panels titled by series name, pinned to one shared value
scale and one automatic decimals count so panels compare honestly (a table of
sparklines is the exception: each row scales to itself unless `scale` is pinned). Special rows (Error, Target, Band
low/high) are carried into every panel; a callout, `cagr` or `difference` with a `series` goes on that series' panel
only, and `variance` is left out. A radar polygon (not `bars` or `stacked`) with `perSpoke` or `decorations.radarBand` is drawn as one chart, since
both compare the series. `columns` overrides the grid
(default: one row up to 3 panels, else a near-square).

**Cascade** (decomposition): each stage's bar is a subset of the previous
one, top-aligned on one volume scale; the complement hangs as a muted
labelled box at each split. Category syntax: `"Stage | Drop label | Group
header"` — part 2 captions the remainder of the split into this stage,
consecutive stages sharing part 3 get one spanning header band.
series[0] = kept counts per stage.

**Radar**: categories = spokes (first at 12 o'clock, clockwise), series =
translucent polygons; keep 5–10 spokes and ≤3 series. With no `scale` the rings
follow the data from zero (or from the lowest negative value) up. **Heatmap**: series =
rows, categories = columns; one global colour scale (diverging through white
when the data spans zero). **Tilemap**: categories = region codes (US postal,
ISO-2 for eu/europe, `EL` reads as GR and `UK` as GB, which has a tile on `europe` only, or NA/LATAM/EU/MEA/SSA/CIS/SA/EA/SEA/OCE for world) —
`us`, `eu` and `europe` are auto-detected from the codes when at least 90% of
them match one layout, or pinned with `map:`. **`world` is never
auto-detected** (its macro codes collide with ISO-2): always set
`map: "world"`. A pin that matches fewer than half of the codes gives way to the layout the
codes name (US postal codes under `map: "europe"` draw the US grid); a pin that
matches more of them stays. A set that matches no layout draws no tiles, only
the hint "Too few codes are on one map …" (the scripts and the pane refuse to put such a chart on a slide). A category that names no tile of
the grid drawn (including every one, under a `map` that matches none) is left out, and
the render scripts say so on stderr, naming the first three and how many.

## Chart-design formalia (baked-in defaults, per "the good chart" practice)

Every chart should carry: a message title, a `footnote` citing source and
period, sorted categories where order is free, labels on the data instead of
a value axis, and — on percentage charts — `hundredPercentNote` so readers
know what 100% is. Use `decorations.connectors` on stacked charts to make
segment development followable, `series.colors` to draw the eye to one data
point, `callouts` to comment on it, and `bands` to mark a reference region.

## Palette

Default 8-slot categorical palette (CVD-validated): `#2a78d6 #1baf7a #eda100
#008300 #4a3aa7 #e34948 #e87ba4 #eb6834`. Waterfall decreases use `#e34948`,
totals `#898781`: `style.negative` and `style.neutral` change those two,
`style.palette` or a per-series `color` the others.

## Output

`scripts/render-pptx.mjs` emits one 13.33×7.5in slide per config with the chart
centred, every bar/label/line as a native PowerPoint shape, and exact pie
geometry (each wedge is a custom-geometry polygon sampled from the same polar
maths as the preview; the OOXML pie preset is not used, so a wedge has no
adjustment handles). The slide takes the chart's own `style.background`
(white by default, and white for a background that draws nothing — `transparent`,
`rgba(0,0,0,0)`, `#0000` — or that cannot be read; an agenda reads `text`, `mutedText`, `gridline`, `background` and `palette` of the same `style`), so
a dark-styled config stays readable.
`scripts/render-svg.mjs` emits SVGs for fast visual QA, on the chart's own
`style.background` too. Both accept an
`"agenda"` config and isolate a failing one, so a single bad entry cannot throw
away the rest of the batch. An agenda holds at most 16 chapters (the row text is about 9 pt at 16): both
scripts print a note naming how many were left out, and refuse a slide whose `highlight` is not a whole number from `-1` to the last chapter drawn (0 is the first; an absent or null one is the plain overview),
since it would highlight nothing. A chapter is text or a number; an object (`{"title": "Intro"}`) is refused, naming its position.
Both print, per chart, a note on stderr counting the value cells the engine read as blank ("35%", "1,234", an object; `null` is a deliberate
blank and is not counted) and quoting the first with its place, and refuse a chart none of whose values can be read, and a gantt
with no `Start`, `End` or `Milestone` row or no readable date in them. Both take the output as the second word, never a flag (`c.json deck.pptx`, not
`c.json -o deck.pptx`), and refuse one that starts with `-` (unless `--` stands before it) or is the input file; `render-pptx.mjs` also refuses one that would be written over a file that is no `.pptx`.
They also say, once per chart, which text field is an object or a list (title, footnote, axis title, category names, series names): it is drawn blank, never as "[object Object]".

Each chart lands as **one grouped object carrying its own config**, so a deck
rendered here opens in the SSF Charts task pane exactly like one the pane drew:
select a chart, click *Edit selected chart*, change the data, update it in
place. The grouping and the `POWERCHART_CONFIG` tag are injected into the OOXML
after pptxgenjs is done — it can express neither — by the same code the add-in
runs, so the two outputs cannot drift apart. Image-mode charts get the tag on
the picture, so they are re-editable too. The tag part also records the chart's
frame origin, so the first edit in the pane lands the chart where it stands. For
a chart drawn as shapes it carries the scene fingerprint too (`POWERCHART_SCENE`,
from the `sceneFingerprint` the library exports), which the pane checks before it
patches only the shapes an edit changed, so that first edit can already be an
in-place write rather than a redraw. An image-mode chart has none: its first
edit is a full redraw, which is what stamps the fingerprint later edits patch
against. An `"agenda"` slide is the exception: loose shapes, no
group and no tag, exactly as the pane's *Insert agenda slides* draws one — it is
text, not a chart, and there is no data in it to edit. It is always drawn as
native shapes, whatever `render` says.

The chart's text alternative travels too: the same one-line summary the SVG
puts in `<desc>` is written as the group's alt text, so PowerPoint shows it
under *Edit Alt Text* and a screen reader announces it. Image-mode charts carry
it on the picture. (pptxgenjs itself exposes alt text on pictures and native
charts only — the group's comes from the same OOXML post-pass that writes the
config tag.)

One known limit of the headless pptx: the deck font is Segoe UI (no config
field selects it, and the deck's theme does not reach it: PowerPoint's Replace
Fonts does, after inserting, though the labels are measured in Segoe UI).
