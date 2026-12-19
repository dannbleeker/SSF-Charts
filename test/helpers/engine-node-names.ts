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
export function allEngineNodeNames(): Map<string, string> {
  const seen = new Map<string, string>();
  const take = (scene: Scene, where: string) => {
    for (const n of scene.nodes) if (n.name && !seen.has(n.name)) seen.set(n.name, where);
  };
  for (const { kind } of CHART_KINDS) {
    const s = sampleConfig(kind) as unknown as Record<string, unknown>;
    const one = { ...s, data: { ...(s.data as object), series: (s.data as { series: unknown[] }).series.slice(0, 1) } };
    for (const base of [s, one])
      for (const o of OVERLAYS)
        for (const legend of [true, false])
          for (const text of [true, false]) {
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
