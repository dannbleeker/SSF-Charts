import { buildChart } from "../../src/core/chart";
import { CHART_KINDS, sampleConfig } from "../../src/core/samples";
import { buildAgendaScene } from "../../src/core/agenda";
import {
  buildCheckbox,
  buildHarveyBall,
  buildKpiTile,
  buildProcessFlow,
  buildTableScene,
} from "../../src/core/elements";
import type { ChartConfig } from "../../src/core/types";
import type { Scene } from "../../src/core/scene";
import { withOptionData } from "./sweep-options";

/** Option overlays applied on top of every kind's sample; an overlay a kind ignores changes nothing. */
const OVERLAYS: Record<string, unknown>[] = [
  {},
  { horizontal: true },
  { secondaryAxis: true },
  { logScale: true },
  { pareto: true },
  { multiples: { columns: 2 } },
  { pie: { explode: [0], breakout: [1], semi: true } },
  { pie: { variableRadius: true } },
  { boxplot: { showMean: true, jitter: true, notch: true } },
  {
    heatmap: { totals: "both", cluster: true, calendar: true, sizeEncode: true, symbols: "sign", mode: "diverging" },
  },
  { otherBucket: { max: 2 } },
  { tilemap: { shape: "hex", glyph: "bars" } },
  { butterfly: { split: 1 } },
  { scatter: { spread: "x", trendDegree: 2 } },
  { axisBreak: { from: 1, to: 2 } },
  { segmentOrder: "descending" },
  { categorySort: "ascending" },
  { gapWidth: 10, overlap: 20 },
  { waterfall: { totals: [1] } },
  { render: "shapes" },
  {
    decorations: {
      totals: true,
      grandTotal: true,
      cagr: { from: 0, to: 1 },
      segmentLabels: true,
      seriesLabels: true,
      legend: true,
      gridlines: true,
      valueAxis: true,
      categoryAxis: true,
      difference: { from: 0, to: 1 },
      valueLines: [{ mode: "mean" }],
      variance: { actual: 0, reference: 1, mode: "percent", goodIsUp: true },
      legendAlso: [{ label: "x", color: "#000" }],
    },
  },
  {
    decorations: {
      totals: false,
      segmentLabels: false,
      seriesLabels: false,
      categoryAxis: false,
      valueAxis: false,
      gridlines: false,
    },
  },
  // Every option the layouts read, one at a time and in the combinations the
  // engine's own layouts exercise. The orphan class this sweep exists for: a
  // stem the grammar missed (band, fill, mean, spacer) left that shape behind on
  // Update, and each came from an option no earlier overlay turned on.
  { waterfall: { spacerIndices: [1] } },
  { waterfall: { totalIndices: [2], spacerIndices: [1], detailGroups: [{ of: 3, indices: [0, 1] }] } },
  { boxplot: { showMean: true, jitter: true, notch: true } },
  { labels: { other: "Rest" } },
  { numberFormat: { suffix: "%", forceSign: true, decimals: 2 } },
  { logScale: true, horizontal: true },
  { scale: { min: 0, max: 20 } },
  { categorySort: "descending" },
  { gantt: { lanes: "owner", workingDays: true } },
  { map: "world" },
  { map: "eu" },
  { map: "us" },
  { scatter: { markers: ["circle", "diamond"], spread: "y", trendDegree: 3 } },
  { heatmap: { totals: "both", cluster: true } },
  { labelOffsets: { a: { dx: 3, dy: 3 } } },
  { multiples: { columns: 3 } },
  { multiples: { columns: 2 }, horizontal: true },
  { render: "image" },
  { gapWidth: 0.8, overlap: 0.5 },
  { scale: { min: -50, max: 500 } },
  { otherBucket: { max: 3 } },
  { tilemap: { glyph: "bars" } },
  {
    decorations: {
      bands: [
        { axis: "y", from: 1, to: 3, label: "B" },
        { axis: "x", from: 0, to: 1, label: "Q" },
      ],
    },
  },
  { decorations: { callouts: [{ text: "hi", category: 1 }] } },
  { decorations: { forecastFrom: 2 } },
  { decorations: { quadrants: { x: 2, y: 2, labels: ["a", "b", "c", "d"] } } },
  { decorations: { marginals: "both" } },
  { decorations: { connectors: true } },
  { decorations: { hundredPercentNote: true } },
  { decorations: { valueLine: { mode: "mean" } } },
  { decorations: { valueLines: [{ mode: "value", value: 3 }, { mode: "mean" }] } },
  { decorations: { difference: { from: 0, to: 2, percent: true } } },
  { decorations: { difference: { from: 0, to: 2, fromValueLine: 0 } } },
  { decorations: { spacerIndices: [1] } },
  { decorations: { spacerIndices: [2], totalIndices: [3], detailGroups: [{ of: 3, indices: [0, 1] }] } },
  { decorations: { totalIndices: [0, 3], detailGroups: [{ of: 0, indices: [1, 2] }], connectors: true } },
  { decorations: { fillBetween: [0, 1] } },
  { decorations: { xExtent: [0, 10], dates: true } },
  { decorations: { totalIndices: [1] } },
  { decorations: { smooth: true } },
  { decorations: { labelContent: ["value", "percent", "series", "category"] } },
  { decorations: { tickMode: "data" } },
  { decorations: { gridShape: "circle" } },
  { decorations: { valueAxis: "datamarks" } },
  { decorations: { variance: { actual: 0, reference: 1, mode: "absolute" } } },
  { decorations: { cagr: { from: 0, to: 2, series: 1 } } },
  { decorations: { tightLabelPriority: "line" } },
];

/**
 * Every option in `src/core/types.ts` that changes what a layout draws, one or two at a time:
 * the decoration switches (bar style, stepped, smooth, bridge gaps, bump, slope, sparkline,
 * trajectory, summary bars, critical path, radar band), the per-kind groups (radar, combo,
 * boxplot, heatmap, scatter, gantt, pie, tilemap, butterfly) and the series/ data row types.
 * A node family one of these switches on, that no earlier overlay turned on, is an orphan on
 * the next Update: that is how `bar-c-s`, `grid-0.25`, `line-a-ba` and `cell-sign` got past.
 */
const OPTION_OVERLAYS: Record<string, unknown>[] = [
  { decorations: { barStyle: "lollipop" } },
  { decorations: { barStyle: "dot" } },
  { decorations: { barStyle: "range" } },
  { decorations: { stepped: "before" } },
  { decorations: { stepped: "after" } },
  { decorations: { stepped: "center", fillBetween: [0, 1] } },
  { decorations: { smooth: true, bridgeGaps: true } },
  { decorations: { bridgeGaps: true } },
  { decorations: { bump: true } },
  { decorations: { slope: true } },
  { decorations: { trajectory: true } },
  { decorations: { summaryBars: true, criticalPath: true } },
  { decorations: { sparkline: true } },
  { decorations: { sparkline: true }, multiples: { columns: 2 } },
  { decorations: { radarBand: true } },
  { decorations: { fillOpacity: 0.3 } },
  { radar: { perSpoke: true } },
  { radar: { bars: true } },
  { radar: { bars: true, perSpoke: true } },
  { radar: { stacked: true } },
  { combo: { columns: "clustered" } },
  { combo: { columns: "stacked" } },
  { combo: { columns: "stacked100" } },
  { combo: { columns: "waterfall" } },
  { combo: { columns: "mekko" } },
  { combo: { columns: "area" } },
  { combo: { lineAxes: "independent" } },
  { combo: { columns: "stacked", lineAxes: "independent" } },
  { boxplot: { meanSd: true, whiskers: "minmax" } },
  { boxplot: { meanSd: true, jitter: true } },
  { boxplot: { quartileMethod: "inclusive", iqrMultiplier: 3 } },
  { gantt: { workdays: [1, 2, 3] } },
  { gantt: { workdays: true, lanes: "owner" } },
  { heatmap: { totals: "row" } },
  { heatmap: { totals: "column", calendar: true } },
  { heatmap: { symbols: "sign", sizeEncode: true } },
  { heatmap: { symbols: "sign", mode: "diverging", cluster: true } },
  { heatmap: { color: "#336699", negativeColor: "#cc3333", mode: "sequential" } },
  { scatter: { spread: "y", spreadLimit: 1 } },
  { scatter: { markers: ["circle", "diamond", "triangle"] } },
  { pie: { explode: [0, 1], breakout: [2, 3] } },
  { pie: { breakout: [0] } },
  { pie: { semi: true } },
  { tilemap: { shape: "hex" } },
  { butterfly: { split: 2 } },
  { pareto: true, horizontal: true },
  { decorations: { cagr: { from: 0, to: 2 } }, categorySort: "descending" },
  { decorations: { cagr: { from: 0, to: 2 } }, pareto: true },
  { decorations: { totals: true, grandTotal: true }, horizontal: true },
  { decorations: { variance: { actual: 0, reference: 1, mode: "percent" } }, horizontal: true },
  { decorations: { labelContent: ["percent"], segmentLabels: true } },
  { decorations: { hundredPercentNote: true, connectors: true }, horizontal: true },
  { decorations: { valueAxis: true, gridlines: true } },
  { decorations: { valueAxis: true, gridlines: true }, horizontal: true },
  { decorations: { valueAxis: true, gridlines: true, tickMode: "data" } },
  {
    decorations: {
      valueLines: [
        { mode: "value", value: 0.5 },
        { mode: "value", value: 7.5 },
      ],
    },
  },
  { decorations: { bands: [{ axis: "y", from: 0.5, to: 1.5 }] } },
  { decorations: { quadrants: { x: 2.5, y: 2.5 } } },
  { decorations: { forecastFrom: 1 } },
  { waterfall: { totalIndices: [1, 3] }, horizontal: true },
  { style: { palette: [] } },
  { style: { palette: ["", "red", "#abc"] } },
  { segmentOrder: "reverse" },
  { segmentOrder: "ascending" },
];

/** The scenes the element builders produce (they are drawn and updated through the same path). */
export function elementScenes(): Scene[] {
  return [
    ...[0, 0.25, 1].map((f) => buildHarveyBall(f)),
    ...(["yes", "no", "partial"] as const).map((c) => buildCheckbox(c)),
    buildProcessFlow(["a", "b", "c"], 1),
    buildKpiTile({ label: "L", value: "1", delta: "+2", note: "n" } as never),
    buildTableScene(
      [
        ["h1", "h2"],
        ["a", "b"],
        ["Total", "3"],
      ],
      480,
      { header: true, rules: true, totalRow: true, banding: true } as never,
    ),
    buildAgendaScene(["one", "two"], { current: 0 } as never),
  ];
}

/**
 * Every node name the engine emits across every chart kind x every option overlay
 * x legend on/off x title/footnote on/off, plus the element builders, mapped to
 * the first place it was seen.
 */
/**
 * The names the layouts give a series row that is not a series: error bars, a
 * target, a peer band, a mean. Each switches a node family on (`error-N`,
 * `target-N`, `band-N`, `mean-N`) that a plain sample never draws.
 */
const SPECIAL_ROWS = ["Error", "Error+", "Error\u2212", "Target", "Band low", "Band high", "Mean", "Outliers"];

/** `base` with the special rows appended, each carrying the first series' values (scaled so a band has a width). */
function withSpecialRows(base: Record<string, unknown>): Record<string, unknown> {
  const data = base.data as { series: { name: string; values: (number | null)[] }[] };
  const first = data.series[0];
  if (!first) return base;
  const rows = SPECIAL_ROWS.map((name, i) => ({
    name,
    values: first.values.map((v) =>
      v == null ? v : name === "Band low" ? v * 0.8 : name === "Band high" ? v * 1.2 : v * (0.1 + i / 20),
    ),
  }));
  return { ...base, data: { ...data, series: [...data.series, ...rows] } };
}

/** A data scale: how a base's values are rewritten. A value is where a name takes its number from (a tick, a gridline, a group), so the SCALE decides which numbers a name can carry. */
const SCALES: [string, (v: number, k: number) => number][] = [
  ["x0.001", (v) => v * 0.001],
  ["x1", (v) => v],
  ["x1e7", (v) => v * 1e7],
  ["x1e22", (v) => v * 1e22],
  ["x1e-9", (v) => v * 1e-9],
  ["negative", (v) => -v],
  ["signed", (v, k) => (k % 2 ? -v : v)],
  ["fractional", (v) => v / 7 + 0.05],
];

/** `base` with every value put through `f` (a null stays null). */
export function scaledBase(
  base: Record<string, unknown>,
  f: (v: number, k: number) => number,
): Record<string, unknown> {
  const data = base.data as { series: { name: string; values: (number | null)[] }[] };
  return {
    ...base,
    data: {
      ...data,
      series: data.series.map((s) => ({ ...s, values: s.values.map((v, k) => (v == null ? v : f(v, k))) })),
    },
  };
}

/** The sample, then over its first series alone, over raw boxplot observations, with the special rows, and at each data scale. */
export function basesOf(kind: ChartConfig["kind"]): [string, Record<string, unknown>][] {
  const s = sampleConfig(kind) as unknown as Record<string, unknown>;
  const one = { ...s, data: { ...(s.data as object), series: (s.data as { series: unknown[] }).series.slice(0, 1) } };
  return [
    ["sample", s],
    ["one series", one],
    ["special rows", withSpecialRows(s)],
    ["raw observations", withOptionData("boxplot", s)],
    ...SCALES.map(([n, f]): [string, Record<string, unknown>] => [n, scaledBase(s, f)]),
    ...SCALES.slice(2).map(([n, f]): [string, Record<string, unknown>] => [
      `${n} signed rows`,
      scaledBase(withSpecialRows(s), f),
    ]),
  ];
}

/** Recursive merge of plain objects; an array or a scalar in `b` replaces. */
function merge(a: unknown, b: unknown): unknown {
  if (!b || typeof b !== "object" || Array.isArray(b) || !a || typeof a !== "object" || Array.isArray(a)) return b;
  const out: Record<string, unknown> = { ...(a as Record<string, unknown>) };
  for (const [k, v] of Object.entries(b)) out[k] = merge(out[k], v);
  return out;
}

/** Legend and text on, then both off: the sample bases are swept both ways, the scaled ones with the legend on, which is where a name takes a value. */
const BOTH = [
  [true, true],
  [false, false],
] as const;
const ONLY_LEGEND = [[true, true]] as const;

/** Every overlay a sweep applies. */
export const ALL_OVERLAYS: Record<string, unknown>[] = [...OVERLAYS, ...OPTION_OVERLAYS];

/** One build of `base` under `overlays`, or undefined when the engine rejects the config. */
function build(
  base: Record<string, unknown>,
  overlays: Record<string, unknown>[],
  legend: boolean,
  text: boolean,
): Scene | undefined {
  let v: Record<string, unknown> = { ...base, legend };
  for (const o of overlays) v = merge(v, o) as Record<string, unknown>;
  if (text) Object.assign(v, { title: "T", footnote: "F", valueAxisTitle: "V" });
  try {
    return buildChart(v as unknown as ChartConfig);
  } catch {
    return undefined; // an overlay a kind rejects simply contributes nothing
  }
}

/**
 * Every node name the engine emits across every chart kind x every base (the sample, one series,
 * the special rows, raw observations, and eight data scales) x every option overlay x legend
 * on/off, plus the element builders, mapped to the first place it was seen.
 */
let swept: Map<string, string> | undefined;
/** Memoised: the sweep takes a quarter of a minute, and one file may ask twice. */
export function allEngineNodeNames(): Map<string, string> {
  if (swept) return swept;
  const seen = new Map<string, string>();
  const take = (scene: Scene | undefined, where: string) => {
    if (scene) for (const n of scene.nodes) if (n.name && !seen.has(n.name)) seen.set(n.name, where);
  };
  for (const { kind } of CHART_KINDS)
    for (const [label, base] of basesOf(kind))
      for (const o of ALL_OVERLAYS)
        for (const [legend, text] of label === "sample" || label.startsWith("raw") ? BOTH : ONLY_LEGEND)
          take(build(base, [o], legend, text), `${kind} ${label} ${JSON.stringify(o)}`);
  for (const sc of elementScenes()) take(sc, "element");
  swept = seen;
  return seen;
}

/** A small seeded generator (mulberry32): the same seed draws the same configs on every machine. */
function rng(seed: number): () => number {
  let a = seed >>> 0;
  return () => {
    a = (a + 0x6d2b79f5) >>> 0;
    let t = a;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

/**
 * `count` random configs: a kind, a base (data scale included), two to five overlays mixed
 * together, a size, legend on or off. The names every one emits, mapped to the config's seed
 * and index so a failing name can be rebuilt. The sweep above holds every option ALONE; this
 * is what holds them TOGETHER, where a node family two options switch on jointly lives.
 */
export function fuzzEngineNodeNames(seed: number, count: number): Map<string, string> {
  const next = rng(seed);
  const pick = <T>(xs: readonly T[]): T => xs[Math.floor(next() * xs.length)];
  const seen = new Map<string, string>();
  for (let i = 0; i < count; i++) {
    const { kind } = pick(CHART_KINDS);
    const [label, base] = pick(basesOf(kind));
    const overlays = Array.from({ length: 2 + Math.floor(next() * 4) }, () => pick(ALL_OVERLAYS));
    const sized = { ...base, width: 200 + Math.floor(next() * 800), height: 120 + Math.floor(next() * 500) };
    const scene = build(sized, overlays, next() < 0.5, next() < 0.5);
    if (scene)
      for (const n of scene.nodes)
        if (n.name && !seen.has(n.name))
          seen.set(n.name, `seed ${seed} #${i}: ${kind} ${label} ${JSON.stringify(overlays)}`);
  }
  return seen;
}
