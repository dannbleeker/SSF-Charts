/** A point shape, re-exported from ./geometry, which owns what a marker may be. */
import type { MarkerSymbol } from "./geometry";
export type { MarkerSymbol };

/** Chart kinds supported by the layout engine (think-cell equivalents in comments). */
export type ChartKind =
  | "stacked" // think-cell "Stacked" column chart
  | "clustered" // "Clustered"
  | "stacked100" // "100%" chart
  | "waterfall" // "Waterfall" (build up/down, "e" totals)
  | "mekko" // "Mekko" / Marimekko with %-axis
  | "line" // "Line"
  | "area" // "Area"
  | "butterfly" // two back-to-back bar charts sharing one scale
  | "scatter" // "Scatter" — X/Y rows, labelled points
  | "bubble" // "Bubble" — scatter + Size row
  | "gantt" // Gantt (Start/End rows), numeric or calendar timeline
  | "combo" // stacked columns + line series (Series.type === "line")
  | "pie" // pie chart (first series)
  | "doughnut" // doughnut variant of pie
  | "boxplot" // box-and-whisker: precomputed Min/Q1/Median/Q3/Max rows or raw samples
  | "radar" // spider chart: categories = spokes, series = polygons
  | "heatmap" // matrix: series = rows, categories = columns, value → color
  | "tilemap" // tile-grid cartogram: categories = region codes, value → color
  | "cascade" // decomposition: each stage is a subset of the previous one
  | "funnel" // pipeline stages as centered bands, width ∝ value
  | "waffle" // 10×10 unit grid, part-to-whole (categories = parts)
  | "treemap" // squarified rect packing, area ∝ value; "Group | Item" → 2 levels
  | "sunburst" // nested wedge rings from a "Group | Item" hierarchy
  | "violin" // distribution shape per category (mirrored density) from raw samples
  | "candlestick"; // OHLC financial bars (Open/High/Low/Close rows)

export interface Series {
  name: string;
  /**
   * One value per category; null = blank cell. A string that spells a finite number
   * in plain decimal or exponent syntax (`"10"`, `" 2.5 "`, `"1e2"`) is read as that
   * number; any other string (hex, `Infinity`, `1,5`, empty) is a blank cell.
   * A pie or doughnut draws only positive cells: a negative one is no slice and is
   * left out of the shares and of the doughnut hole's total.
   */
  values: (number | null)[];
  /**
   * Override the palette color for this series. Drawn by the column family,
   * line, area, combo, mekko, butterfly, boxplot, violin, radar, tilemap (the
   * ramp's hue) and waterfall (the increase colour); not by the kinds that
   * colour by category or by value (pie, doughnut, funnel, cascade, waffle,
   * treemap, sunburst, heatmap), scatter/bubble (`Group`, `Color`), gantt or
   * candlestick. See "Colours & style" in the manual for the matrix.
   */
  color?: string;
  /**
   * Per-category fill overrides ("color on a data point"); null cells keep the series color.
   * Drawn by the column family, line, combo, pie, doughnut, cascade, funnel,
   * waffle, mekko, butterfly, boxplot (ungrouped), violin, tilemap (the tile
   * fill, in the first series), radar (only as bars, `radar.bars`, with one series:
   * one fill per category) and treemap/sunburst (flat, first series). Not
   * drawn by area, the radar polygon, waterfall, scatter, bubble, gantt, heatmap or
   * candlestick, where a cell is not a mark of its own.
   */
  colors?: (string | null)[];
  /**
   * Hatch/dot pattern over the series fill. Column-family segments; SVG/preview
   * renders the pattern, PowerPoint output degrades to the solid fill.
   */
  pattern?: "diagonal" | "crosshatch" | "dots" | "horizontal";
  /**
   * Combo charts: how this series renders over the columns. "line" connects the
   * points; "marker" draws unconnected points only (a per-category benchmark or target).
   * A marker series is only right on the columns' own scale: don't put one on a
   * `secondaryAxis` or under `combo.lineAxes: "independent"`.
   */
  type?: "column" | "line" | "marker";
  /**
   * Stack group for clustered-stacked charts. Series sharing a stack index stack
   * together; different indices sit side by side within each category.
   */
  stack?: number;
  /**
   * IBCS scenario, encoded in the FILL. Column family only:
   *   AC (actual)        → solid fill
   *   PY (previous year) → lighter solid
   *   PL / BU (plan/budget) → outlined / hollow (fill + a coloured border)
   *   FC (forecast)      → hatched (diagonal pattern; a tint with an edge in the live add-in)
   * The two-letter code is appended to the series' legend/label.
   */
  scenario?: "AC" | "PY" | "PL" | "BU" | "FC";
}

export interface ChartData {
  categories: string[];
  series: Series[];
  /**
   * think-cell's "100%=" row: per-category denominators for 100% charts. A column
   * whose series sum to less than this stays short of full height. Default: the column sum.
   */
  hundredPercent?: (number | null)[];
  /** think-cell's "X extent" row (Mekko): explicit column widths, scaled to the chart width. */
  xExtent?: (number | null)[];
  /** Set when datasheet cells were parsed as calendar dates (days since the Unix epoch); Gantt then draws a month/year timeline. */
  dates?: boolean;
}

export interface WaterfallOptions {
  /** Categories drawn as cumulative totals (think-cell's "e" cell): from the baseline to the running total, whatever the cell value. */
  totalIndices?: number[];
  /**
   * Blank spacer categories that draw no bar and leave a gap. The running total
   * carries across and the dashed connector bridges the gap. Give the category an
   * empty name so no axis label shows.
   */
  spacerIndices?: number[];
  /**
   * "Of which" detail groups: `indices` decompose column `of`'s delta into a
   * sub-bridge that is OFF the chain: no running total, and the main connector
   * steps over the group from `of` to the next chain column. The parent is named,
   * never inferred. At most 256 groups of 256 indices each are kept (as for
   * `totalIndices` and `spacerIndices`). `indices` should be contiguous and sit
   * after `of`. Values that don't sum to the parent's delta render as authored.
   */
  detailGroups?: { of: number; indices: number[] }[];
}

/** think-cell style decorations, all computed from layout anchors. */
export interface Decorations {
  /**
   * Series the legend must name that are NOT in `cfg.data.series`. Set by the
   * layout, never by a caller: some in a config are ignored. A combo draws its LINE series itself, outside the
   * column config the legend is built from, so it lists them here. It lives on
   * `Decorations` because `decor` is what reaches both the legend's reservation and its draw.
   */
  legendAlso?: { label: string; color: string; stroke?: string; strokeWidth?: number }[];
  /**
   * Extra room over the plot, in points, for a growth arrow that must clear a column between its ends or the label of a
   * waterfall's gap to its target. Set by `buildChart` (`arrowShortfall`), never by a caller: one in a config is ignored.
   */
  headroom?: number;
  /** The chart's maximum is pinned, so its plot gives up nothing for an arrow. Set by `buildChart` as `headroom` is; a config's is ignored. */
  plotKept?: boolean;
  /**
   * Value label inside each segment (hidden automatically when it doesn't fit). On a waterfall it
   * labels every bar (the total bars too, unless `totals` is set to false); on a cascade it is the
   * in-bar value and share and the remainder captions.
   */
  segmentLabels: boolean;
  /**
   * Series labels to the right of the last category (think-cell placement); on the butterfly the two
   * flank headers and the split legend, on a grouped box plot its group legend, on a tile map its
   * glyph legend, on a radar its key. Kinds that show one series, or none by name, ignore it.
   */
  seriesLabels: boolean;
  /** Column totals above each column. On a waterfall: the labels of the total bars (default: with `segmentLabels`). */
  totals: boolean;
  /**
   * Grand total: one label at the top-right of a stacked/clustered column chart
   * showing the sum of every category total. Independent of `totals`; ignored on a
   * 100%-stacked chart.
   */
  grandTotal?: boolean;
  /**
   * IBCS variance tier: a strip below the columns of signed bars, the deviation of
   * series `actual` from series `reference` (indices) per category. `mode` is the absolute Δ
   * (default) or relative Δ%. `goodIsUp` (default true) colours up green and down
   * red; set false for cost-like metrics. Vertical column family only.
   */
  variance?: {
    actual: number;
    reference: number;
    mode?: "absolute" | "percent";
    goodIsUp?: boolean;
  };
  /**
   * Combo charts only. Which labels survive when the frame is too small for both
   * the column totals and the line's point labels, and they still collide after
   * de-collision (a fact about the data, which no layout change fixes).
   * `"columns"` (default) keeps the totals and drops the colliding point labels;
   * `"line"` reverses it. A chart where nothing collides keeps both.
   */
  tightLabelPriority?: "columns" | "line";
  /**
   * Category labels below the baseline; on the butterfly the names in the centre gutter, on a radar
   * (and radial bars) the perimeter names, on a cascade the stage names. Kinds whose names are the
   * marks themselves (pie, doughnut, scatter, bubble, Gantt, tile map, waffle, treemap, sunburst)
   * ignore it; `labelContent` says which of them can leave the name out.
   */
  categoryAxis: boolean;
  /**
   * Numeric value axis on the left (off by default, as in think-cell).
   * "datamarks" draws Tufte-style tick dashes + labels with no axis line.
   */
  valueAxis: boolean | "datamarks";
  /** Tick placement for datamark axes: "nice" round values (default) or "data", ticks at the two ends of the scale only. */
  tickMode?: "nice" | "data";
  /** Radar: gridline web shape (default "polygon", business style). */
  gridShape?: "polygon" | "circle";
  /** Radar: series fill opacity (default 0.18; 0.25 for a single series, 0.55 stacked). */
  fillOpacity?: number;
  gridlines: boolean;
  /**
   * Segment label content: any combination of value, percent (of its column; of its
   * own stack where a category has several), series name, and category name.
   * Default: ["value"] (["percent"] on 100% charts).
   *
   * READ BY: the column kinds (stacked, clustered, 100%), line, combo, mekko, pie, doughnut, scatter,
   * bubble, and — as one label per cell — waterfall (percent = share of the opening bar), butterfly
   * (percent = share of the row over both flanks) and funnel (percent = share of the first stage).
   * IGNORED by area, gantt, boxplot, radar, heatmap, tilemap, cascade, waffle, treemap, sunburst, violin
   * and candlestick: they print no per-cell value label that these four parts could rewrite (the pane
   * hides the control for them).
   */
  labelContent?: ("value" | "percent" | "series" | "category")[];
  /** CAGR arrow between two categories; `series` computes it on one series. */
  cagr?: {
    from: number;
    to: number;
    series?: number;
    /**
     * Engine-set, not authored: the number of periods between the two categories
     * as they stood BEFORE a category sort or pareto moved them.
     */
    periods?: number;
  };
  /**
   * Difference arrow between two category indices. Without `series` it is a
   * total difference arrow (column totals); with `series` it is a level
   * difference arrow comparing the cumulative level at that series (on 100% and
   * Marimekko charts, which have no value axis, that series' own values).
   */
  difference?: {
    from: number;
    to: number;
    /** Print the change in percent (the default) or, when false, as a number. */
    percent?: boolean;
    series?: number;
    /** Anchor the arrow's start at valueLines[fromValueLine] instead of a column. */
    fromValueLine?: number;
  };
  /** Value lines: at fixed values or at the mean of the categories' values (what each kind counts as one is in the manual). At most 256 entries are kept. */
  valueLines?: ({ mode: "mean" } | { mode: "value"; value: number })[];
  /** @deprecated legacy single value line; normalized into valueLines. */
  valueLine?: { mode: "mean" } | { mode: "value"; value: number };
  /** Connector lines joining segment boundaries of adjacent stacked columns/bars. Stacked/100% charts (single stack group). */
  connectors?: boolean;
  /**
   * Speech-bubble callouts commenting on a value: anchored to a column top,
   * or to the cumulative level of `series` within it. dx/dy nudge the bubble
   * from its default spot above the anchor. At most 256 entries are kept.
   */
  callouts?: { text: string; category: number; series?: number; dx?: number; dy?: number }[];
  /**
   * Shaded background bands drawn behind the data. axis "y" spans a value range;
   * axis "x" spans category indices (scatter/bubble: both axes are in value units).
   * At most 256 are kept.
   */
  bands?: { axis: "x" | "y"; from: number; to: number; color?: string; label?: string }[];
  /** Render a "100% = N" note in the footnote line. Pie/doughnut (series total) and 100% charts (uniform denominator). */
  hundredPercentNote?: boolean;
  /** Line charts: categories from this index on are forecast (dashed segments, hollow markers, a divider at the boundary). */
  forecastFrom?: number;
  /**
   * Scatter/bubble: one X/Y crossing shades four quadrant zones with
   * optional corner labels ([top-left, top-right, bottom-left, bottom-right]).
   */
  quadrants?: { x: number; y: number; labels?: [string?, string?, string?, string?] };
  /**
   * Scatter/bubble: distribution histograms in a gutter along the top (x) and/or
   * right (y) margin. Bins SUBDIVIDE the axis's own nice ticks, so every tick is a
   * bin edge. The gutter takes real space: the plot shrinks, and the marginals are
   * dropped rather than drawn if that would leave it too small to be a chart.
   */
  marginals?: "x" | "y" | "both";
  /** Clustered charts: draw columns as lollipops (stem + dot), plain dots (Cleveland dot plot), or a two-series dumbbell range (dot–line–dot). */
  barStyle?: "bar" | "lollipop" | "dot" | "range";
  /** Line charts: shade the gap between two series (indices) as a ribbon. */
  fillBetween?: [number, number];
  /**
   * Line/area charts: draw stepped segments. "before" jumps to the new value at
   * the start of the interval (VH), "after" holds then jumps at the next category
   * (HV), "center" steps at the interval midpoint (HVH). Area fills follow the steps.
   */
  stepped?: "before" | "after" | "center";
  /**
   * Line charts: draw smooth (Catmull-Rom) curves, sampled to a dense polyline
   * because the renderers have no freeform paths. Ignored when `stepped` is set.
   */
  smooth?: boolean;
  /**
   * Line charts and a combo chart's lines: connect straight across null points instead of breaking the line. Straight,
   * stepped and bump lines, not smooth ones.
   */
  bridgeGaps?: boolean;
  /**
   * Line charts: bump-chart mode. Values are ranks (1 = best), drawn on an
   * inverted integer axis (rank 1 at the top) with "Name" labels at both ends.
   */
  bump?: boolean;
  /**
   * Line charts: slope-chart mode. No value axis or gridlines, vertical
   * hairlines at the first and last category, "Name value" labels at both ends.
   */
  slope?: boolean;
  /** Scatter/bubble: connect the points in datasheet (row) order with a trail and a direction arrowhead. */
  trajectory?: boolean;
  /** Gantt: draw a summary bar on each section-header row, spanning min(start)→max(end) of the activities beneath it. */
  summaryBars?: boolean;
  /**
   * Gantt: highlight the critical path, the dependency chain (over the "After"
   * edges) that ends last, in red. No-op without "After" rows.
   */
  criticalPath?: boolean;
  /**
   * Line/area: sparkline mode, a compact axis-less trend line with an optional
   * leading label and a trailing value, plus min/max/last dots. Pair with
   * `multiples` for one row per series.
   */
  sparkline?: boolean;
  /**
   * Radar: shade the per-spoke min–max envelope of the "peer" series (all but the
   * last) as a band, and draw the last series prominently on top.
   */
  radarBand?: boolean;
}

export interface NumberFormat {
  /** Number of decimals; "auto" picks based on magnitude. */
  decimals: number | "auto";
  /** Append a suffix such as "%" or "€m". */
  suffix?: string;
  /** Show an explicit "+" on positive deltas (waterfall, difference arrows). */
  forceSign?: boolean;
  /** BCP-47 locale for separators, e.g. "de-DE" → 1.234,5. Default en-US. */
  locale?: string;
  /**
   * Group the thousands (1,234 / 1.234). Default true; `false` prints 1234, for
   * numbers that are not quantities (a scatter's X values that are YEARS). Read
   * strictly (`=== false`). Reaches every number printed through `formatNumber`
   * with the chart's format; percent labels (a CAGR arrow, a share) keep their
   * separator. Formats that pick `decimals` and `locale` out of this object by
   * hand must carry `grouping` with them.
   */
  grouping?: boolean;
  /**
   * Not for authors: the largest value of the whole chart, which "auto" decimals read besides the panel's own. Set by
   * the engine on each panel of small multiples, so every panel prints one precision, as the chart drawn whole does.
   */
  autoFrom?: number;
  /** Not for authors: false where a value of the whole chart is not a whole number, so a panel of whole ones keeps the decimal. */
  autoWhole?: boolean;
  /** Not for authors: set by the engine where the values are all whole, and on a logarithmic chart: a number under 10 that is not whole keeps digits of its own beside values in the hundreds. */
  ownUnderTen?: boolean;
}

export interface ChartStyle {
  fontFamily: string;
  /** Base label font size in points. */
  fontSize: number;
  palette: string[];
  /** Ink colors. */
  text: string;
  mutedText: string;
  axis: string;
  gridline: string;
  /** Fill for waterfall decreases / negative deltas. */
  negative: string;
  /** Fill for waterfall totals. */
  neutral: string;
  background: string;
}

export interface ChartConfig {
  kind: ChartKind;
  data: ChartData;
  /**
   * Rotate column charts into bar charts. Applies to stacked, clustered, 100%,
   * waterfall, mekko, line, area, combo and boxplot; decorations that assume a
   * vertical value axis are skipped in horizontal orientation.
   */
  horizontal?: boolean;
  /** Manual value-axis scale. Either end may be pinned; the other stays automatic. */
  scale?: { min?: number; max?: number };
  /** Stacking order of series within each column. `ascending`/`descending` sort per column by value. */
  segmentOrder?: "sheet" | "reverse" | "ascending" | "descending";
  /** Sort categories by column total. Column/Mekko/pie families and butterfly only; order is meaningful for waterfall/Gantt. */
  categorySort?: "ascending" | "descending";
  /** Combo charts: give line series their own right-hand value axis (e.g. margin % over absolute columns). */
  secondaryAxis?: boolean;
  /** Axis break: compress the value range [from, to] into a small band so out-of-scale columns fit. Vertical column/waterfall charts only. */
  axisBreak?: { from: number; to: number };
  /** Units label shown at the top of the value axis (e.g. "€m"). */
  valueAxisTitle?: string;
  /**
   * Manual label nudges, in points, by node name (e.g. {"label-0-2": {dx: 0, dy: -8}}),
   * applied to text nodes after layout. The category in a name is its place as
   * drawn: `categorySort` and `pareto` renumber them.
   */
  labelOffsets?: Record<string, { dx: number; dy: number }>;
  /** Logarithmic value axis (decade ticks). Clustered and line charts, and a combo over clustered columns; positive data. */
  logScale?: boolean;
  /**
   * Column-family gap between columns as a percentage of column width (0–500), as
   * Excel exposes it. 0 makes columns touch; higher makes them thinner. Default 50.
   */
  gapWidth?: number;
  /**
   * Clustered charts: overlap between bars within a category (−100…100), as Excel
   * exposes it. 0 places bars edge to edge; positive overlaps them; negative adds a gap. Default 0.
   */
  overlap?: number;
  /** Source/footnote line rendered bottom-left in small muted text (e.g. "Kilde: Danmarks Statistik, 2024"). */
  footnote?: string;
  /**
   * Pie/doughnut options: `explode` offsets the listed slice indices
   * radially (not on a `semi` gauge); `breakout` (pie only) collapses the listed category indices
   * into one muted "Other" slice and details them in a stacked bar beside
   * the pie, joined by connector lines (Excel's bar-of-pie).
   */
  pie?: {
    explode?: number[];
    breakout?: number[];
    /** Doughnut only: render as a semi-circle (180°) gauge. */
    semi?: boolean;
    /**
     * Variable-radius pie: slice angle still encodes the first series, radius a
     * second metric (a `Radius` datasheet row, or the second series when this is set).
     * Pie only, no breakout.
     */
    variableRadius?: boolean;
  };
  /**
   * Pareto helper: sort categories by the (first non-line) series descending and
   * overlay a cumulative-% line on a secondary axis. For a clustered/combo chart.
   */
  pareto?: boolean;
  /**
   * Small multiples: split a multi-series chart into a grid of single-series
   * panels titled by series name, sharing one value scale
   * (stacked/clustered/line/area/waterfall/radar). Special rows (Error,
   * Target, Band low/high) are carried into every panel. A callout or an
   * arrow that names a `series` is drawn on that series' panel only, one that
   * names none on every panel, and `variance` on none.
   */
  multiples?: { columns?: number };
  /**
   * Boxplot options. Without precomputed Min/Q1/Median/Q3/Max rows, every
   * series row is a raw observation and quartiles/whiskers are computed.
   */
  boxplot?: {
    /** Whisker convention; auto: min/max for precomputed rows, Tukey for raw samples. */
    whiskers?: "tukey" | "minmax";
    /** Quartile method for raw samples (default "exclusive", Excel-style). */
    quartileMethod?: "exclusive" | "inclusive";
    /** Show the mean marker (default: only when a Mean row exists). */
    showMean?: boolean;
    /** Tukey fence multiplier (default 1.5). */
    iqrMultiplier?: number;
    /** Overlay the raw observations as deterministically jittered dots over each box (raw-sample mode only). */
    jitter?: boolean;
    /** Notch each box at the median ± 1.57·IQR/√n interval (raw-sample mode only, where n is known). */
    notch?: boolean;
    /**
     * Mean±SD box variant (raw-sample mode only): the box is mean ± one standard
     * deviation, the centre line the mean, whiskers mean ± 2·SD, instead of quartiles/Tukey.
     */
    meanSd?: boolean;
  };
  /** Tile-grid map layout; omitted → auto-detected from the region codes. */
  map?: "us" | "eu" | "europe" | "world";
  /** Heatmap color options; mode "auto" picks diverging when data spans zero; totals adds sum strips. */
  heatmap?: {
    color?: string;
    negativeColor?: string;
    mode?: "sequential" | "diverging" | "auto";
    totals?: "row" | "column" | "both";
    /**
     * Mark each cell's sign (+ / −) for a reader who cannot use the color
     * (greyscale print, red-green color blindness). Drawn only where the cell has
     * no value label (the label already prints the minus), which is what matters
     * under `sizeEncode`, where labels are suppressed. Inert on one-signed data.
     * Not an up/down arrow: that would read as movement against last period.
     */
    symbols?: "sign";
    /**
     * Calendar layout: a single daily series with date categories is laid out as a
     * weekday (row) × week (column) grid with month labels. Ignored without parseable date categories.
     */
    calendar?: boolean;
    /**
     * Cell-size encoding: each cell shrinks to a centred square whose area encodes
     * the value's magnitude (colour still encodes the signed value).
     */
    sizeEncode?: boolean;
    /** Hierarchical row clustering: reorder rows by average-linkage similarity and draw a dendrogram in a left gutter. Needs 3 to 64 rows and at least 2 columns. */
    cluster?: boolean;
  };
  /**
   * Column family: collapse the long tail of series into one "Other" segment.
   * `max` is the most series the chart shows, "Other" included: it keeps the
   * `max - 1` largest (by absolute total) and sums the rest into Other. No-op when
   * there are already `max` or fewer series.
   */
  otherBucket?: { max?: number };
  /**
   * Tilemap options. `shape: "hex"` draws hexagonal tiles (offset rows) instead
   * of squares. `glyph: "bars"` draws a mini bar chart inside each tile from a
   * multi-series datasheet (one bar per series) instead of a single color.
   */
  tilemap?: { shape?: "square" | "hex"; glyph?: "bars" };
  /**
   * Butterfly options. `split` is the number of series on the left flank (the
   * rest go right); each flank stacks its series. Omitted → series 0 left, series 1 right.
   */
  butterfly?: { split?: number };
  /** Scatter/bubble options. */
  scatter?: {
    /**
     * Overlap relief: nudge markers along ONE axis, leaving the other exact.
     * Position on the NAMED axis becomes approximate, and the footnote says so,
     * quoting the cap. Off by default. Free 2D repulsion is deliberately not
     * offered: it would corrupt both readings of a marker with nothing to bound it.
     */
    spread?: "x" | "y";
    /**
     * Hard cap on the displacement, in DATA UNITS of the `spread` axis (the units
     * the footnote quotes). Default: 2% of that axis's tick range, clamped to at
     * most 10%. A marker never moves further, even if overlap remains.
     */
    spreadLimit?: number;
    /**
     * Point shape per `Group`, cycled like the palette, so the grouping survives
     * greyscale print. `["circle", "diamond"]` gives group 1 circles and group 2
     * diamonds. Off by default (every point a circle). Shape follows Group only: a
     * scatter has no series to hang it on. When set, the legend draws the shapes,
     * also under a `Color` row.
     */
    markers?: MarkerSymbol[];
    /**
     * Degree of the `Trend` row's least-squares fit: 1 (linear, default) through
     * 4 (quartic). A degree above 1 draws a sampled curve, still reporting R².
     * Clamped to points − 2 (so a polynomial needs four points; fewer draw the
     * straight fit). Not `decorations.smooth`, which only smooths a line series.
     */
    trendDegree?: number;
  };
  /** Gantt options — the timeline itself; task data stays in datasheet rows. */
  gantt?: {
    /**
     * Group tasks into lanes under a synthesized header per owner (the middle part
     * of an "Activity | Owner | Remark" category). Opt-in on purpose: row order is
     * the plan's narrative (which is why `categorySort` refuses a Gantt). It is a
     * stable partition: rows keep their order within a lane, tasks with no owner
     * stay together at the end, and `After` dependencies are renumbered.
     */
    lanes?: "owner";
    /**
     * Working-day timeline: non-working days collapse to zero width, so a bar's
     * LENGTH reads as working days (Mon→Mon is 5 units, not 7). `true` = Mon–Fri; an
     * array of ISO weekday numbers (1=Mon … 7=Sun) sets a custom week, e.g. [7,1,2,3,4].
     * `Holiday` rows are excluded too, and weekend/holiday shading switches off.
     * Calendar timelines only (`data.dates`); a no-op on a numeric one.
     */
    workdays?: boolean | number[];
  };
  /**
   * Radar options. `perSpoke` normalizes each spoke to its own maximum, so
   * spokes carrying different KPI units become comparable in shape. The shared
   * numeric ticks are dropped for unlabelled fraction rings at 25/50/75/100 %
   * of each spoke's own scale (0 to its maximum, or from its lowest value where
   * that is negative); the numbers themselves are not printed. `bars` and
   * `stacked` ignore it and share one scale.
   */
  radar?: {
    perSpoke?: boolean;
    /**
     * Radial (polar) bar chart / coxcomb: each category is an equal-angle wedge
     * whose radius encodes its value. Multi-series data stacks the wedges outward.
     */
    bars?: boolean;
    /** Stacked radar: series stack cumulatively along each spoke, as nested filled polygons. */
    stacked?: boolean;
  };
  /** Combo: how the column series render under the lines (default stacked). */
  combo?: {
    /** Base mode under the lines (default stacked). "area" = stacked area. */
    columns?: "stacked" | "clustered" | "stacked100" | "waterfall" | "mekko" | "area";
    /**
     * "independent" gives each line series its own scale (labelled at the points,
     * no shared secondary axis); "shared" (default) puts every line on one secondary axis.
     */
    lineAxes?: "shared" | "independent";
  };
  /** Frame size in points (PowerPoint native unit). */
  width: number;
  height: number;
  title?: string;
  decorations?: Partial<Decorations>;
  waterfall?: WaterfallOptions;
  numberFormat?: Partial<NumberFormat>;
  style?: Partial<ChartStyle>;
  /**
   * Overrides for the few labels the engine injects itself (everything else is
   * user data), so a localized caller can pass a translated word. Defaults are English.
   */
  labels?: {
    /** The auto-collapsed long-tail bucket in column/pie families. Default "Other". */
    other?: string;
    /** The Pareto chart's cumulative-share line (its legend entry and end-of-line name). Default "Cumulative %". */
    cumulative?: string;
  };
  /**
   * How to insert the chart:
   * - `"shapes"` (default): native, editable PowerPoint shapes, re-editable via `POWERCHART_CONFIG`.
   * - `"image"`: one raster picture per chart, which sidesteps the web host's
   *   dense-shape wall (office-js #4272 / #6498). Not editable in PowerPoint after
   *   insert; loses theme colours and blurs on rescale. The config tag round-trips
   *   onto the picture, so "Edit selected chart" still opens it and "Explode to
   *   native shapes" re-renders it as shapes.
   *
   * Renderer support:
   * - Skill (`skill/scripts/render-pptx.mjs`): both modes.
   * - Office.js (`src/render/powerpoint.ts`): image mode is the pane's
   *   "Insert as picture" checkbox, and the density guard turns it on by
   *   itself on the web (`wantsAutoPicture`).
   * - SVG (`src/render/svg.ts`): mode is ignored; the preview is always the vector scene.
   */
  render?: "shapes" | "image";
}

/** Geometry the decoration pass needs from a layout: where each column lives. */
export interface LayoutAnchors {
  /** Center x of each category slot. */
  categoryX: number[];
  /** Width of the column at each category; where the marks are points, the room each has (a slot, or a name's height). */
  categoryWidth: number[];
  /** Where the marks are points: how wide one is. What stands BESIDE a mark is measured from this, not from its room. */
  pointWidth?: number;
  /** y of the visual top of each column (min y across its segments). */
  columnTop: number[];
  /** `columnTop` is each column's share of its own whole (a 100% chart), not where its `columnValue` stands on a scale. */
  shareTops?: boolean;
  /** Column total values (signed sum, or cumulative value for waterfall totals). */
  columnValue: number[];
  /**
   * Whether each category had ANY measured cell, which `columnValue` cannot say
   * because layouts build it with `?? 0`; a mean must skip a blank, not average in a zero.
   * Absent means "every category counts". Every layout that builds `columnValue` with `?? 0` has to answer,
   * since `valueLines` and the difference and CAGR arrows read it on every kind with a value map.
   */
  columnHasData?: boolean[];
  /** The columns a mean leaves out although they are measured: a waterfall's "of which" columns, parts of another. */
  partOfAnother?: boolean[];
  /** The foot of the series names in rows over the plot (a stacked bridge): a number moved up stays under it. */
  legendFoot?: number;
  /** The foot of the period names where they stand OVER the plot (slope, bump): a growth arrow and its caption stay under it. */
  namesFoot?: number;
  /** The values are ranks (a bump chart's): the step between two is no percentage, and has no growth rate. */
  ranks?: boolean;
  /**
   * Per category, per series IN THE CONFIG'S INDEXING (the one a decoration's
   * `series` is written against): where that series' own mark ends, in value units,
   * the level a level arrow, a series CAGR or a callout anchors on. Stacked
   * (columns, area) that is the far edge of its segment, over the baseline or under it; where a
   * series stands on the baseline (clustered, line) it is the series' own value.
   * NaN: there is no such mark (a blank on a line, or a combo's line on
   * its own axis). Absent: this layout publishes no levels, and a series-qualified
   * decoration compares the category totals instead.
   */
  seriesLevels?: number[][];
  /**
   * Per category, per series IN THE CONFIG'S INDEXING: the centre of that series' mark along the category axis, where it
   * differs from `categoryX`. A clustered bar stands beside its neighbours, so a callout naming it anchors here and not at
   * the middle of the cluster. Absent: every series stands on `categoryX` (single-stack stacked, line, area, anything sideways).
   */
  seriesX?: number[][];
  /**
   * Per category: a point inside its own mark, for the kinds whose marks stand on no axis (a treemap's tiles, a sunburst's slices)
   * and whose `categoryX` is therefore a placeholder. A category without a mark has none. Absent: the mark stands at `categoryX`.
   */
  markAt?: ({ x: number; y: number } | undefined)[];
  /** Per category: the centre, across the category axis, of the mark `columnTop` is the top of (the tallest clustered bar, either way round). Absent: `categoryX`. */
  columnTopX?: number[];
  /**
   * Where each series' right-margin name was ANCHORED (its last segment's
   * midpoint) before `seriesLabelNodes` spread them apart. Absent when the chart
   * draws no such names. The combo needs it to lay its line names and column
   * names out together in one gutter.
   */
  seriesLabelAnchors?: (number | null)[];
  /** y coordinate of the zero baseline. */
  baselineY: number;
  /** Plot rectangle. */
  plot: { x: number; y: number; w: number; h: number };
  /** Value → y mapping used by the layout (absent for 100% charts). */
  valueToY?: (v: number) => number;
  /**
   * Value → x mapping, for horizontal (bar) orientation, where the value axis runs
   * left-to-right and `categoryX` holds the category's Y centre. Absent for
   * vertical charts and for 100% bars.
   */
  valueToX?: (v: number) => number;
}
