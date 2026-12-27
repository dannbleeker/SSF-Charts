import type { ChartConfig, ChartKind } from "./types";
import { smoothSteps } from "./layout/line-draw";
import { boxplotBoxes } from "./layout/boxplot";

/** The grid caps `normalizeData` truncates to (see `chart.ts`); the estimate reads the same cut. */
const MAX_CATEGORIES = 4096;
const MAX_SERIES = 256;

/**
 * The most entries kept of any hand-written list: `valueLines`, `callouts`, `bands`,
 * `waterfall.detailGroups` (and the indices in each), `totalIndices`, `spacerIndices` and the
 * pie's `explode` / `breakout`. `normalizeConfig` cuts to it and the estimate prices the same cut.
 */
export const MAX_DECORATION_ITEMS = 256;

/** Nodes one hand-written list entry can draw (at most 3, a callout), padded. */
const PER_LIST_ENTRY = 12;

/** The most native shapes one wedge fans out into (`wedgeFanSteps` 60, plus two stroke edges). */
const WEDGE_SHAPES = 62;

/** A generous node count per drawn cell (category x series) for each kind: marks, labels, markers, gridline stubs, connectors. */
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
 * The kinds that draw per value that is THERE, so a sparse grid is priced by its filled cells.
 * A heatmap or tilemap draws a tile for a blank cell, a pie a slice, an area its slabs across
 * the gap, so those keep the whole grid.
 */
const PER_FILLED_CELL: ReadonlySet<ChartKind> = new Set<ChartKind>(["clustered", "stacked", "stacked100", "line"]);

/**
 * The cells `normalizeData` lays out: every series is PADDED to the category count, so the grid the build walks is
 * categories x series (each cut where `normalizeData` cuts it), whatever the cells hold, blank ones included. This
 * measures that work and is kept apart from the node estimate, an upper bound on what is DRAWN. 0 for a config with no grid.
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

/** Nodes one box draws (whiskers, caps, median, category label), padded for the mean marker and the notch. */
const boxNodes = (o: ChartConfig["boxplot"]) => 8 + (o?.showMean ? 4 : 0) + (o?.notch ? 6 : 0);

/**
 * A boxplot draws a few nodes per BOX (category x group) and one dot per observation plotted: every raw
 * sample with `jitter`, otherwise the outliers, which depend on the values. Below this many nodes the
 * cheap bound (every cell a dot) is used; above it the boxes are worked out (`boxplotBoxes`) and the dots counted.
 */
export const BOXPLOT_EXACT_ABOVE = 60000;

/**
 * What a box draws when worked out exactly: 6 nodes, a mean marker where the box has a mean (an upper
 * bound: a narrow plot may not draw it), and 9 more office shapes for a NOTCHED box, whose ten-point
 * polygon is one node but counts as ten in `estimateOfficeShapes`. The generous `boxNodes` would
 * over-price a notched, meaned box 2.5-3.7x and get it refused by the prebuild slack.
 */
const EXACT_BOX_NODES = 6;
const EXACT_MEAN_NODES = 1;
const EXACT_NOTCH_NODES = 9;

/** Longest string `normalizeData` still reads as a number (`MAX_NUMBER_CHARS * 4`); a longer one is a blank there. */
const MAX_NUMBER_TEXT = 1600;

/**
 * A stored cell as the build reads it: a finite number, or a string that parses as one, else a blank (null).
 *
 * The exact path sorts every cell, and `sort((a, b) => a - b)` on an array or object cell coerces it to
 * text on EVERY comparison. `normalizeData` blanks those cells before the build, so pricing them as
 * blanks loses nothing; a short string is parsed and may over-price, never under.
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
    // Inside the try: `values` can be anything, and the sorts must see only numbers or blanks (`boxplotCell`).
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
 * An UPPER BOUND on how many scene nodes `buildChart(config)` can draw, and on the native shapes they
 * become (a wedge fans out, `estimateOfficeShapes`), from the config's grid alone (categories x series, or
 * the filled cells for the kinds that draw per value, times the kind's multiplier) and NO layout, so the render
 * can refuse an oversized chart BEFORE `buildChart` runs. Compare it with `MAX_PART_IDS`: a chart it passes
 * may still be refused by the exact count, but one it refuses would never have fitted. A big boxplot sorts
 * its cells, coerced to numbers or blanks first so the work is bounded by the grid caps.
 *
 * Deliberately loose (about 2-3x a typical chart). A malformed config (no data, non-arrays) answers a
 * small constant: `buildChart` refuses those itself.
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
