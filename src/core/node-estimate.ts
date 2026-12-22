import type { ChartConfig, ChartKind } from "./types";
import { smoothSteps } from "./layout/line-draw";
import { boxplotBoxes } from "./layout/boxplot";

/** The grid caps `normalizeData` truncates to (see `chart.ts`); the estimate reads the same cut. */
const MAX_CATEGORIES = 4096;
const MAX_SERIES = 256;

/**
 * The most entries kept of any list a person writes by hand: `valueLines`,
 * `callouts`, `bands`, `waterfall.detailGroups` (and the indices in each), `totalIndices`,
 * `spacerIndices` and the pie's `explode` / `breakout`. `normalizeConfig` cuts to it and the estimate
 * prices the same cut, so a stored config cannot ask for more than this many of anything.
 * Documented in the manual's Limits.
 */
export const MAX_DECORATION_ITEMS = 256;

/** Nodes one hand-written list entry can draw: measured at 3 at most (a callout), padded. */
const PER_LIST_ENTRY = 12;

/** The most native shapes one wedge fans out into (`wedgeFanSteps` 60, plus two stroke edges). */
const WEDGE_SHAPES = 62;

/**
 * Per drawn cell (category x series) — marks, their labels, markers, gridline
 * stubs, connectors — a generous count per kind, measured by the sweep in
 * `test/node-estimate.test.ts` and padded.
 */
const PER_CELL: Record<ChartKind, number> = {
  stacked: 8,
  clustered: 8,
  stacked100: 8,
  waterfall: 10,
  mekko: 8,
  line: 8,
  area: 8,
  butterfly: 8,
  scatter: 8,
  bubble: 8,
  gantt: 10,
  combo: 10,
  pie: WEDGE_SHAPES * 2,
  doughnut: WEDGE_SHAPES * 2,
  boxplot: 12,
  radar: 12,
  heatmap: 6,
  tilemap: 6,
  cascade: 8,
  funnel: 8,
  waffle: 8,
  treemap: 8,
  sunburst: WEDGE_SHAPES * 3,
  violin: 12,
  candlestick: 12,
};

/**
 * The kinds whose marks, labels and markers are drawn per value that is THERE: a blank cell draws
 * nothing, so a sparse grid is priced by its filled cells. (A heatmap or tilemap draws a tile for a
 * blank one, a pie a slice, an area its slabs across the gap — measured: a sparse area drew more than
 * its filled cells — so those keep the whole grid.)
 */
const PER_FILLED_CELL: ReadonlySet<ChartKind> = new Set<ChartKind>(["clustered", "stacked", "stacked100", "line"]);

/**
 * The cells `normalizeData` lays out for this config: every series is PADDED to the category count, so the grid
 * the build and `valueExtent` walk is categories x series, each cut where `normalizeData` cuts it, whatever those
 * cells hold. A 16 KB tag of 4,096 blank categories and 256 series is 1,048,576 cells (0.2 s in `valueExtent`, 0.9 s
 * in the build) though it draws nothing, and `estimateNodeCount` prices it by its filled cells, or not at all. This
 * is the measure of THAT work, kept apart from the node estimate, which is an upper bound on what is DRAWN. 0 for a
 * config with no grid. Two array lengths and a product: cheap enough to ask before anything is read.
 */
export function paddedGridCells(config: ChartConfig): number {
  const data = config?.data;
  const C = Array.isArray(data?.categories) ? Math.min(data.categories.length, MAX_CATEGORIES) : 0;
  const S = Array.isArray(data?.series) ? Math.min(data.series.length, MAX_SERIES) : 0;
  return C * S;
}

/** Cells of the first `C` categories of `series` that hold something (anything but null or undefined). */
function filledCells(series: unknown[], C: number): number {
  let n = 0;
  for (const s of series) {
    const values = (s as { values?: unknown })?.values;
    if (!Array.isArray(values)) continue;
    const m = Math.min(values.length, C);
    for (let c = 0; c < m; c++) if (values[c] != null) n++;
  }
  return n;
}

/** Nodes one box draws, whiskers, caps, median and its category label (measured 6; 16 with the mean marker and the notch), padded. */
const boxNodes = (o: ChartConfig["boxplot"]) => 8 + (o?.showMean ? 4 : 0) + (o?.notch ? 6 : 0);

/**
 * A boxplot draws a few nodes per BOX (category x group) and one dot per observation the chart
 * plots: every raw sample with `jitter`, otherwise the outliers - which, unlike the grid, depend on
 * the values. Below this many nodes the cheap bound (every cell a dot) is the answer: it cannot
 * reach the shape limit anyway, so how loose it is does not matter. Above it the boxes are
 * worked out (`boxplotBoxes`, the sorts the build itself does) and the dots counted, so a stored
 * config with jitter on a big sample is sized by its observations - and an ordinary one, whose
 * outliers are few, is not refused for a bound it never comes near.
 */
export const BOXPLOT_EXACT_ABOVE = 60000;

/**
 * What a box draws once the grid is big enough to be worked out exactly, measured: 6 (5 sideways, or
 * in raw-sample mode), a mean marker beyond that where the box has a mean (the plot may be too
 * narrow to draw it, so this is an upper bound), and 9 more office shapes for a NOTCHED box, whose
 * ten-point polygon fans out (a notch is one node, but `estimateOfficeShapes` counts it as ten).
 * The generous `boxNodes` stays the price of the cheap bound, where the chart is small enough that
 * a wide box can draw every extra - and where the estimate is nowhere near a limit. Priced like
 * that, a notched, meaned summary boxplot was estimated at 2.5-3.7x what it draws, and the
 * prebuild slack (1.5) refused one that the exact count accepts.
 */
const EXACT_BOX_NODES = 6;
const EXACT_MEAN_NODES = 1;
const EXACT_NOTCH_NODES = 9;

/** Longest string `normalizeData` still reads as a number (`MAX_NUMBER_CHARS * 4`); a longer one is a blank there. */
const MAX_NUMBER_TEXT = 1600;

/**
 * A stored cell as the build reads it: a finite number, or a string that parses as one, else a blank (null).
 *
 * The exact path sorts every cell, and `sort((a, b) => a - b)` on a cell that is an array or an object
 * coerces it to text on EVERY comparison: a cell of `[0.5, 1.5]` cost 3.6 s a tag, and a few such tags
 * froze the pane for a minute. `normalizeData` turns those cells into blanks before the build, so pricing
 * them as blanks loses nothing; a string is parsed (short ones only) and may over-price, never under.
 */
function boxplotCell(v: unknown): number | null {
  const n = typeof v === "string" ? (v.length <= MAX_NUMBER_TEXT ? Number(v) : NaN) : v;
  return typeof n === "number" && Number.isFinite(n) ? n : null;
}

function boxplotNodes(config: ChartConfig, C: number, S: number, seriesList: unknown[]): number {
  const perBox = boxNodes(config.boxplot);
  const groups = new Set<string>();
  for (const s of seriesList.slice(0, S)) {
    const name = (s as { name?: unknown })?.name;
    groups.add(typeof name === "string" && name.includes("|") ? name.split("|").slice(1).join("|").trim() : "");
  }
  const base = 600 + 12 * groups.size;
  const cheap = base + C * groups.size * perBox + C * S * 1.5;
  if (cheap <= BOXPLOT_EXACT_ABOVE) return cheap;
  let drawnBoxes = 0;
  let dots = 0;
  try {
    // Built inside the try, from arrays only, every cell a number or a blank: a stored config's `values` can be
    // anything, and the sorts below must see only numbers (see `boxplotCell`).
    const cut = {
      ...config,
      data: {
        ...config.data,
        categories: config.data.categories.slice(0, C),
        series: seriesList.slice(0, S).map((s) => {
          const values = (s as { values?: unknown })?.values;
          return { ...(s as object), values: Array.isArray(values) ? values.slice(0, C).map(boxplotCell) : [] };
        }),
      },
    } as ChartConfig;
    for (const g of boxplotBoxes(cut).grouped)
      for (const b of g) {
        if (!b) continue;
        drawnBoxes += EXACT_BOX_NODES + (b.mean != null ? EXACT_MEAN_NODES : 0);
        if (config.boxplot?.notch && !config.boxplot.meanSd && b.samples && b.samples.length >= 3)
          drawnBoxes += EXACT_NOTCH_NODES;
        dots += config.boxplot?.jitter && b.samples ? b.samples.length : b.outliers.length;
      }
  } catch {
    return cheap; // malformed values: the build refuses them itself
  }
  return base + drawnBoxes + dots * 1.25;
}

/**
 * An UPPER BOUND on how many scene nodes `buildChart(config)` can draw, and on the
 * native shapes they become (a wedge fans out, `estimateOfficeShapes`), worked out
 * from the config's grid alone — categories x series (the cells that hold a value, for the kinds that
 * draw per value), with the kind's multiplier —
 * and NO layout, so it is cheap enough to ask before building anything: a few
 * array lengths and arithmetic, microseconds even at the caps (4096 x 256). The one exception is a
 * big boxplot, which sorts its cells; they are coerced to numbers or blanks first, so that work is bounded
 * by the grid caps whatever a cell holds (an array, an object, a long string), never by its content.
 *
 * It exists for the render to refuse an oversized chart BEFORE `buildChart` runs.
 * `assertDrawable` can only refuse a scene that already exists, and a dense chart
 * can run the process out of memory first. Compare the answer with the shape limit
 * (`MAX_PART_IDS`); a chart it passes may still be refused afterwards by the exact
 * count, but one it refuses is never a chart that would have fitted.
 *
 * The bound is deliberately loose (about 2-3x a typical chart) and is checked
 * against every kind over a sweep of grid sizes and options. A malformed config
 * (no data, non-arrays) answers a small constant: `buildChart` refuses those itself.
 */
export function estimateNodeCount(config: ChartConfig): number {
  const data = config?.data;
  const categories = Array.isArray(data?.categories) ? data.categories.length : 0;
  const seriesList = Array.isArray(data?.series) ? data.series : [];
  const C = Math.min(categories, MAX_CATEGORIES);
  const S = Math.min(seriesList.length, MAX_SERIES);
  // Own keys only: `"constructor" in PER_CELL` is true, and its cost per cell is not a number.
  const kind = Object.prototype.hasOwnProperty.call(PER_CELL, config.kind) ? config.kind : "stacked";
  if (kind === "boxplot" && Array.isArray(data?.categories))
    return boxplotNodes(config, C, S, seriesList) + listEntryNodes(config) + (config.multiples ? S * 600 : 0);
  const cells = PER_FILLED_CELL.has(kind) ? filledCells(seriesList.slice(0, S), C) : C * S;
  // Axes, gridlines, legend, titles, footnote, totals, per-category and per-series text.
  let total = 600 + 12 * C + 12 * S + cells * PER_CELL[kind];
  // The 100 squares of a waffle do not depend on the grid.
  if (kind === "waffle") total += 400;
  // A smooth line: the samples per segment, which shrink as the chart gets dense.
  if (config.decorations?.smooth && (kind === "line" || kind === "combo" || kind === "area")) {
    total += cells * smoothSteps(cells);
  }
  total += listEntryNodes(config);
  // Small multiples draw each series in a panel of its own, each with its own chrome.
  if (config.multiples) total += S * 600;
  return total;
}

/** The list lengths, each cut where `normalizeConfig` cuts it. */
function listEntryNodes(config: ChartConfig): number {
  const len = (v: unknown) => (Array.isArray(v) ? Math.min(v.length, MAX_DECORATION_ITEMS) : 0);
  const d = config.decorations;
  let entries =
    len(d?.valueLines) + len(d?.callouts) + len(d?.bands) + len(config.pie?.explode) + len(config.pie?.breakout);
  entries += len(config.waterfall?.totalIndices) + len(config.waterfall?.spacerIndices);
  const groups = config.waterfall?.detailGroups;
  if (Array.isArray(groups)) {
    for (const g of groups.slice(0, MAX_DECORATION_ITEMS)) entries += 1 + len((g as { indices?: unknown })?.indices);
  }
  return entries * PER_LIST_ENTRY;
}
