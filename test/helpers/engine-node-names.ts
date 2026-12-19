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

/** The scenes the element builders produce (they are drawn and updated through the same path). */
function elementScenes(): Scene[] {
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

/**
 * Every node name the engine emits across every chart kind x every option overlay
 * x legend on/off x title/footnote on/off, over the sample, over its first series
 * alone, over raw boxplot observations and over the sample with the special rows
 * (error, target, band, mean) added, plus the element builders, mapped to the
 * first place it was seen.
 */
export function allEngineNodeNames(): Map<string, string> {
  const seen = new Map<string, string>();
  const take = (scene: Scene, where: string) => {
    for (const n of scene.nodes) if (n.name && !seen.has(n.name)) seen.set(n.name, where);
  };
  for (const { kind } of CHART_KINDS) {
    const s = sampleConfig(kind) as unknown as Record<string, unknown>;
    const one = { ...s, data: { ...(s.data as object), series: (s.data as { series: unknown[] }).series.slice(0, 1) } };
    const bases = [s, one, withSpecialRows(s), withOptionData("boxplot", s)];
    for (const base of bases)
      for (const o of OVERLAYS)
        for (const [legend, text] of [
          [true, true],
          [false, false],
        ] as const) {
          const v: Record<string, unknown> = { ...base, ...o, legend };
          if (text) Object.assign(v, { title: "T", footnote: "F", valueAxisTitle: "V" });
          if (o.decorations) v.decorations = { ...((s.decorations as object) ?? {}), ...(o.decorations as object) };
          try {
            take(buildChart(v as unknown as ChartConfig), kind);
          } catch {
            // an overlay a kind rejects simply contributes nothing
          }
        }
  }
  for (const sc of elementScenes()) take(sc, "element");
  return seen;
}
