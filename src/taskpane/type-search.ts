import type { ChartKind } from "../core/types";

/** What else a chart type is called, or which other chart it draws. Its caption and its `kind` are always searched too. */
const ALSO: Partial<Record<ChartKind, string>> = {
  stacked: "bar, column, histogram",
  clustered: "bar, column, grouped, histogram, bullet, target, lollipop",
  stacked100: "bar, column, percent, stacked 100%, share",
  waterfall: "bridge, build-up",
  mekko: "marimekko, mosaic",
  line: "trend, sparkline, profile, slope",
  butterfly: "tornado, population pyramid, mirror",
  scatter: "xy, dot, quadrant",
  gantt: "timeline, schedule, project plan",
  combo: "pareto, bar and line, column and line, secondary axis",
  doughnut: "donut, ring, gauge",
  boxplot: "box and whisker",
  radar: "spider, web",
  heatmap: "matrix",
  tilemap: "geography, country, state",
  funnel: "pipeline, conversion",
  candlestick: "stock, ohlc",
};

/** Lower case, without the words that name any chart, and without spaces and hyphens: "Heat map" and "heatmap" are one search. */
const bare = (text: string): string =>
  text
    .toLowerCase()
    .replace(/\b(charts?|graphs?|plots?|diagrams?)\b/g, "")
    .replace(/[\s-]/g, "");

/** Does this chart type answer the search? An empty one, or one that says only "chart", is answered by every type. */
export function matchesTypeSearch(kind: ChartKind, label: string, query: string): boolean {
  const q = bare(query);
  return [label, kind, ...(ALSO[kind] ?? "").split(",")].some((name) => bare(name).includes(q));
}
