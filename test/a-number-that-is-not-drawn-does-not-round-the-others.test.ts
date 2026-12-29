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
    .nodes.filter(
      (n): n is TextNode => n.kind === "text" && /label|value|total/.test(n.name ?? "") && /\d/.test(n.text),
    )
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

/** Three parts under ten that add up to more: their sum is printed only where it is asked for, and only then rounds them. */
const parts = [[4.4], [3.4], [2.4]];
const one: Partial<ChartConfig> = { width: 900, height: 500 };
const nums = (
  kind: ChartKind,
  rows: (number | null)[][],
  decorations: ChartConfig["decorations"],
  more: Partial<ChartConfig> = {},
) =>
  labels(kind, rows, { ...one, decorations: { segmentLabels: true, seriesLabels: false, ...decorations }, ...more })
    .filter((t) => !/^[ABC]$/.test(t))
    .sort();

it.each([
  ["stacked", {}, {}],
  ["stacked", {}, { horizontal: true }],
  ["clustered", {}, {}],
  ["stacked100", { labelContent: ["value"] }, {}],
  ["stacked100", { labelContent: ["value"], totals: true }, {}],
] as [ChartKind, ChartConfig["decorations"], Partial<ChartConfig>][])(
  "a sum that is not printed: %s %j %j",
  (kind, decorations, more) => {
    const printed = nums(kind, parts, decorations, { ...more, ...only(parts) });
    expect(printed).toEqual(expect.arrayContaining(["2.4", "3.4", "4.4"]));
  },
);

it("a sum that is printed still sets one precision", () => {
  expect(nums("stacked", parts, { totals: true }, only(parts))).toEqual(["10", "2", "3", "4"]);
});

it("a category's sum over two stacks, of which only the stacks' own are printed", () => {
  const data: ChartConfig["data"] = {
    categories: ["A"],
    series: [
      { name: "S0", values: [2.5], stack: 0 },
      { name: "S1", values: [2.5], stack: 0 },
      { name: "S2", values: [6.5], stack: 1 },
    ],
  };
  expect(nums("stacked", [], { totals: true }, { data })).toEqual(expect.arrayContaining(["2.5", "5.0", "6.5"]));
});

it.each(["pie", "doughnut"] as const)("the total of a %s", (kind) => {
  const said = nums(kind, [[4.4, 3.4, 2.4]], { labelContent: ["value"] });
  expect(said).toEqual(kind === "pie" ? ["2.4", "3.4", "4.4"] : ["10", "2", "3", "4"]);
});

it("a Marimekko's column without a width", () => {
  const data = (c: number): ChartConfig["data"] => ({
    categories: ["A", "B", "C"],
    series: [{ name: "S0", values: [3, 4, c] }],
    xExtent: [2, 3, 0],
  });
  expect(nums("mekko", [], {}, { data: data(1.5) })).toEqual(nums("mekko", [], {}, { data: data(2) }));
});

/** The rows as a chart of one category. */
function only(rows: number[][]): Partial<ChartConfig> {
  return { data: { categories: ["A"], series: rows.map((values, i) => ({ name: `S${i}`, values })) } };
}
