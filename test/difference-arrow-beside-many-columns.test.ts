import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { overlaps, tightBox } from "../src/core/collide";
import type { LineNode, RectNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/**
 * With many columns the gap after the last one is narrower than the difference arrow's place, and the arrow was drawn through the
 * series names; its caption, left with no room, stood on the last column. And a caption at the right edge was cut off there.
 */
const twelve = [100, 112, 125, 140, 157, 176, 197, 221, 248, 277, 311, 348];
const chart = (n: number, kind = "stacked", fontSize = 11): ChartConfig =>
  ({
    kind,
    width: 480,
    height: 300,
    style: { fontSize },
    data: {
      categories: twelve.slice(0, n).map((_, i) => `Y${i + 1}`),
      series: [
        { name: "A", values: twelve.slice(0, n) },
        { name: "B", values: twelve.slice(0, n).map((v) => v * 0.4) },
      ],
    },
    decorations: { totals: true, valueAxis: true, seriesLabels: true, difference: { from: 0, to: n - 1 } },
  }) as ChartConfig;

describe("the difference arrow beside many columns", () => {
  for (const kind of ["stacked", "clustered"])
    for (const n of [4, 8, 12])
      it(`stands left of the series names, its caption on no column: ${kind}, ${n} columns`, () => {
        const nodes = buildChart(chart(n, kind)).nodes;
        const arrow = nodes.find((x) => x.name === "diff-line") as LineNode;
        const names = nodes.filter((x): x is TextNode => x.kind === "text" && /^series-label-/.test(x.name ?? ""));
        expect(names).toHaveLength(2);
        for (const t of names) expect(tightBox(t).x).toBeGreaterThan(arrow.x1 + 2);
        const cap = tightBox(nodes.find((x) => x.name === "diff-label") as TextNode);
        const bars = nodes.filter((x): x is RectNode => x.kind === "rect" && /^(seg|bar)-/.test(x.name ?? ""));
        expect(bars.filter((r) => overlaps(cap, r)).map((r) => r.name)).toEqual([]);
      });
  it("keeps its caption's bold glyphs, drawn wider than estimated, inside the chart", () => {
    const nodes = buildChart({
      kind: "waterfall",
      width: 640,
      height: 360,
      style: { fontSize: 16 },
      data: {
        categories: ["Q3 25", "Pipeline", "Win rate", "Deal size", "Churn", "Discounts", "Q4 25"],
        series: [
          { name: "ARR", values: [820, 140, 55, 38, -70, -48, 0] },
          { name: "Target", values: [820, 1000, 1010, 1000, 940, 860, 900] },
        ],
      },
      waterfall: { totalIndices: [0, 6] },
      title: "ARR bridge",
      footnote: "Source: CRM",
      decorations: { segmentLabels: true, categoryAxis: true, difference: { from: 0, to: 6 } },
    } as unknown as ChartConfig).nodes;
    const cap = tightBox(nodes.find((x) => x.name === "diff-label") as TextNode);
    expect(cap.x + cap.w * 1.09).toBeLessThanOrEqual(640);
  });
});
