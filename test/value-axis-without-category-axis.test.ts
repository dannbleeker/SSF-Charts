import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { CHART_KINDS, sampleConfig } from "../src/core/samples";
import { labelLines, textWidth } from "../src/core/scene";
import type { TextNode } from "../src/core/scene";
import type { ChartConfig, ChartKind } from "../src/core/types";

const cfgOf = (kind: ChartKind, over: Record<string, unknown> = {}) =>
  ({ ...JSON.parse(JSON.stringify(sampleConfig(kind))), width: 480, height: 300, ...over }) as ChartConfig;

function inkBottom(t: TextNode): number {
  const lines = labelLines(t.text).length;
  const H = lines * t.fontSize * 1.2;
  const y0 = t.valign === "top" ? t.y : t.valign === "bottom" ? t.y + t.h - H : t.y + t.h / 2 - H / 2;
  void textWidth;
  return y0 + H - t.fontSize * 0.1;
}

describe("value axis ticks stay inside the frame", () => {
  const KINDS: ChartKind[] = [
    "clustered",
    "stacked",
    "line",
    "area",
    "waterfall",
    "combo",
    "boxplot",
    "violin",
    "candlestick",
    "stacked100",
  ];
  it("with the category axis off and the value axis on", () => {
    const bad: string[] = [];
    for (const kind of KINDS) {
      const cfg = cfgOf(kind, { decorations: { categoryAxis: false, valueAxis: true } });
      const sc = buildChart(cfg);
      for (const t of sc.nodes.filter((n): n is TextNode => n.kind === "text" && !!(n as TextNode).text)) {
        if (t.name === "value-axis" && inkBottom(t) > sc.height + 0.5)
          bad.push(
            `${kind}: value-axis "${t.text}" ink ends ${(inkBottom(t) - sc.height).toFixed(1)}pt below the frame`,
          );
      }
    }
    expect(bad).toEqual([]);
  });

  it("sideways, and with the secondary axis a pareto adds", () => {
    const bad: string[] = [];
    const cases: Record<string, unknown>[] = [
      { horizontal: true, decorations: { categoryAxis: false, valueAxis: true } },
      { pareto: true, decorations: { categoryAxis: false, valueAxis: true } },
    ];
    for (const over of cases) {
      for (const { kind } of CHART_KINDS) {
        const sc = buildChart(cfgOf(kind, over));
        for (const t of sc.nodes.filter((n): n is TextNode => n.kind === "text" && !!(n as TextNode).text))
          if (inkBottom(t) > sc.height + 0.5)
            bad.push(`${kind} ${JSON.stringify(over).slice(0, 20)}: ${t.name} "${t.text}"`);
      }
    }
    expect(bad).toEqual([]);
  });

  it("with no data at all", () => {
    const bad: string[] = [];
    for (const kind of KINDS) {
      const cfg = cfgOf(kind, {
        data: { categories: [], series: [] },
        decorations: { categoryAxis: false, valueAxis: true },
      });
      const sc = buildChart(cfg);
      for (const t of sc.nodes.filter((n): n is TextNode => n.kind === "text" && !!(n as TextNode).text))
        if (inkBottom(t) > sc.height + 0.5 || t.y < -0.5) bad.push(`${kind}: ${t.name} "${t.text}"`);
    }
    expect(bad).toEqual([]);
  });
});
