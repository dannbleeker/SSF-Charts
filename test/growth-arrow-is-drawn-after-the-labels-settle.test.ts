import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { LineNode, SceneNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import { inkOf } from "./helpers/label-ink";

/**
 * The growth arrow was placed first and the labels moved after it: the grand total, a difference caption and the number of
 * the column it points at then stood on its line or its head. It is placed last, over the labels where they ended.
 */
const series = (...rows: number[][]) => rows.map((values, i) => ({ name: `S${i + 1}`, values }));
const chart = (rows: number[][], decorations: object, extra: object = {}): ChartConfig =>
  ({
    kind: "stacked",
    width: 480,
    height: 300,
    data: { categories: rows[0].map((_, i) => `C${i + 1}`), series: series(...rows) },
    decorations: { totals: true, ...decorations },
    ...extra,
  }) as ChartConfig;

const struck = (nodes: SceneNode[]) => {
  const a = nodes.find((n) => n.name === "cagr-line") as LineNode;
  expect(a).toBeDefined();
  return nodes
    .filter((n): n is TextNode => n.kind === "text" && !!n.text && n.name !== "cagr-label")
    .filter((t) => {
      const b = inkOf(t);
      for (let i = 0; i <= 400; i++) {
        const x = a.x1 + ((a.x2 - a.x1) * i) / 400;
        const y = a.y1 + ((a.y2 - a.y1) * i) / 400;
        if (x > b.x0 && x < b.x1 && y > b.y0 && y < b.y1) return true;
      }
      return false;
    })
    .map((t) => `${t.name} ${t.text}`);
};

const segments = [
  [41, 46, 56, 61, 66, 69, 76, 79, 87, 94, 95, 100],
  [36, 41, 43, 48, 50, 56, 59, 64, 72, 75, 78, 80],
  [26, 32, 32, 38, 41, 43, 49, 49, 53, 58, 59, 61],
];
const cases: [string, ChartConfig][] = [
  [
    "the grand total",
    chart(
      segments,
      { grandTotal: true, cagr: { from: 0, to: 11 } },
      { width: 720, height: 400, title: "Revenue by segment", style: { fontSize: 14 } },
    ),
  ],
  [
    "a difference caption",
    chart(
      [
        [42, 51, 62, 66, 75, 84, 94, 102],
        [34, 42, 48, 55, 64, 68, 77, 83],
        [28, 34, 35, 43, 46, 51, 58, 63],
      ],
      { segmentLabels: true, valueAxis: true, cagr: { from: 0, to: 7 }, difference: { from: 0, to: 1 } },
      { width: 320, height: 200, title: "Revenue", style: { fontSize: 14 } },
    ),
  ],
  [
    "the number the arrow starts over",
    chart(
      [
        [1000, 24, 46],
        [800, 17, 34],
      ],
      { cagr: { from: 0, to: 2 } },
      { kind: "clustered", width: 720, height: 400 },
    ),
  ],
];

describe("the growth arrow is placed after the labels have settled", () => {
  it.each(cases)("it does not run through %s", (_, cfg) => {
    expect(struck(buildChart(cfg).nodes)).toEqual([]);
  });

  it("its head stands clear over the tallest column's own number", () => {
    const { nodes } = buildChart(
      chart(
        [[99, 99, 95, 99, 127, 147, 141, 100, 71, 72]],
        { cagr: { from: 1, to: 5 } },
        { kind: "clustered", width: 360 },
      ),
    );
    const head = nodes.find((n) => n.name === "cagr-line") as LineNode;
    const number = inkOf(nodes.find((n) => n.name === "total-5") as TextNode);
    expect(number.y0 - head.y2).toBeGreaterThanOrEqual(5);
  });
});
