import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig, ChartKind } from "../src/core/types";
import type { TextNode } from "../src/core/scene";

/** Men, Women and a Total row as a butterfly: 0.5 and 1.2 printed as "1" and "1", because of the size of a row that is not in the chart. */
const labels = (kind: ChartKind, rows: (number | null)[][], more: Partial<ChartConfig> = {}) => {
  const cfg: ChartConfig = {
    kind,
    width: 480,
    height: 300,
    data: { categories: ["A", "B", "C"], series: rows.map((values, i) => ({ name: `S${i}`, values })) },
    ...more,
  };
  return buildChart(cfg)
    .nodes.filter((n): n is TextNode => n.kind === "text" && /label|value/.test(n.name ?? "") && /\d/.test(n.text))
    .filter((n) => !/^S\d/.test(n.text))
    .map((n) => n.text);
};

it("a butterfly's third row", () => {
  const drawn = [
    [0.5, 1.5, 0.7],
    [1.2, 0.9, 1.1],
  ];
  const plain = labels("butterfly", drawn);
  expect(plain).toContain("0.5");
  expect(labels("butterfly", [...drawn, [17, 24, 18]])).toEqual(plain);
});

it("a butterfly's rows under a split are all drawn, and all count", () => {
  const rows = [
    [2.5, 1.5, 0.7],
    [1.2, 0.9, 1.1],
    [170, 240, 180],
  ];
  expect(labels("butterfly", rows, { butterfly: { split: 1 } })).toContain("170");
});

it("a Marimekko's negative cell", () => {
  const with0 = labels("mekko", [[2.5, 3.5, 0]]);
  expect(with0).toContain("2.5");
  expect(labels("mekko", [[2.5, 3.5, -500]])).toEqual(with0);
});

it.each(["pie", "funnel", "waffle", "cascade"] as const)("a %s's second row", (kind) => {
  const plain = labels(kind, [[2.5, 1.5, 0.7]]);
  expect(plain.length).toBeGreaterThan(0);
  expect(
    labels(kind, [
      [2.5, 1.5, 0.7],
      [170, 240, 180],
    ]),
  ).toEqual(plain);
});
