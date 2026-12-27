import type { ChartKind } from "../core/types";

/** What else a chart type is called, or which other chart it draws. Its caption and its `kind` are always searched too. */
const ALSO: Partial<Record<ChartKind, string>> = {
  stacked: "bar, column, histogram, horizontal",
  clustered: "bar, column, horizontal, grouped, side by side, histogram, bullet, target, lollipop",
  stacked100: "bar, column, horizontal, percent, %, stacked 100%, share",
  waterfall: "bridge, build-up, walk",
  mekko: "marimekko, mosaic",
  line: "trend, time series, sparkline, profile, slope",
  area: "stacked",
  butterfly: "tornado, population pyramid, mirror",
  scatter: "xy, dot, quadrant",
  gantt: "timeline, schedule, project plan",
  combo: "combination, pareto, bar and line, column and line, secondary axis",
  doughnut: "donut, ring, gauge",
  boxplot: "box and whisker",
  radar: "spider, web",
  heatmap: "map, matrix",
  tilemap: "map, geography, country, state",
  funnel: "pipeline, conversion",
  candlestick: "stock, ohlc",
};

/** The words that name any chart: alone ("pie chart"), or grown onto the end of a word ("piechart", "scatterplot"). */
const CHART_WORD = /(chart|graph|plot|diagram)s?$/;

/** Such a word on its way: "pie ch" is "pie" so far. */
const startsChartWord = (w: string) => ["chart", "graph", "plot", "diagram"].some((c) => c.startsWith(w));

const wordsOf = (text: string): string[] =>
  text
    .toLowerCase()
    .split(/[^\p{L}\p{N}%]+/u)
    .filter(Boolean);

/**
 * Does this chart type answer the search? Every word of it begins a word of the type's names ("stacked bar", "bars"), or all of it
 * together begins one name ("water fall"). An empty search, or one with nothing in it but "chart", "and" or punctuation, is answered by every type.
 */
export function matchesTypeSearch(kind: ChartKind, label: string, query: string): boolean {
  const asked = wordsOf(query)
    .filter((w, i, all) => w !== "and" && !(i > 0 && i === all.length - 1 && startsChartWord(w)))
    .map((w) => w.replace(CHART_WORD, ""))
    .filter(Boolean);
  const names = [label, kind, ...(ALSO[kind] ?? "").split(",")].map(wordsOf);
  const begins = (q: string) => names.some((name) => name.some((w) => w.startsWith(q)));
  const whole = asked.join("");
  return (
    asked.every((q) => begins(q) || (q.length > 3 && q.endsWith("s") && begins(q.slice(0, -1)))) ||
    names.some((name) => name.join("").startsWith(whole))
  );
}
