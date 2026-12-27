import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { overlaps, segmentHitsBox, tightBox } from "../src/core/collide";
import type { LineNode, PolygonNode, RectNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

const draw = (cfg: object) => buildChart({ width: 320, height: 200, ...cfg } as ChartConfig).nodes;
type Nodes = ReturnType<typeof draw>;
const texts = (nodes: Nodes, name: RegExp) =>
  nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text && name.test(n.name ?? ""));
/** The numbers of the bars that a stem or a cap of an error bar runs through. */
const struck = (nodes: Nodes) => {
  const whiskers = nodes.filter((n): n is LineNode => n.kind === "line" && /^error-/.test(n.name ?? ""));
  expect(whiskers.length).toBeGreaterThan(0);
  return texts(nodes, /^label-\d+-\d+$/)
    .filter((t) => whiskers.some((l) => segmentHitsBox(l.x1, l.y1, l.x2, l.y2, tightBox(t))))
    .map((t) => t.text);
};
const outside = (nodes: Nodes) =>
  texts(nodes, /^label-\d+-\d+$/)
    .filter((t) => {
      const seg = nodes.find((n): n is RectNode => n.kind === "rect" && n.name === t.name!.replace("label", "seg"));
      return seg && !overlaps(tightBox(t), seg);
    })
    .map((t) => t.text);

describe("a bar's own number and the error bar that runs down into the bar", () => {
  const sales = [
    { name: "Sales", values: [40, 55, 62] },
    { name: "Error", values: [25, 30, 35] },
  ];
  const gain = [
    { name: "Baseline", values: [40, 45, 42] },
    { name: "Gain", values: [20, 26, 18] },
    { name: "Error", values: [10, 12, 9] },
  ];
  for (const [what, kind, series] of [
    ["clustered", "clustered", sales],
    ["stacked", "stacked", gain],
  ] as const)
    for (const horizontal of [false, true])
      it(`do not cross: ${what}${horizontal ? " sideways" : ""}`, () => {
        const nodes = draw({
          kind,
          horizontal,
          width: 480,
          height: 300,
          data: { categories: ["Q1", "Q2", "Q3"], series },
          decorations: { segmentLabels: true, totals: true },
        });
        expect(struck(nodes)).toEqual([]);
        expect(outside(nodes)).toEqual([]);
      });
});

it("in a small chart the number stands beside the stem off the cap, or under it", () => {
  const nodes = draw({
    kind: "stacked",
    data: {
      categories: ["C1", "C2", "C3", "C4", "C5", "C6"],
      series: [
        { name: "S0", values: [68, 37, 57, 21, 23, 31] },
        { name: "S1", values: [22, 43, 80, 56, 35, 23] },
        { name: "Error", values: [16, 10, 30, 4, 6, 11] },
      ],
    },
    decorations: { segmentLabels: true, totals: true },
  });
  const digits = texts(nodes, /^label-1-/).map((t) => {
    const b = tightBox(t);
    return { t, ink: { ...b, y: b.y + b.h * 0.2, h: b.h * 0.6 } };
  });
  const lines = nodes.filter((n): n is LineNode => n.kind === "line" && /^error-/.test(n.name ?? ""));
  expect(digits).toHaveLength(6);
  expect(
    digits.filter((d) => lines.some((l) => segmentHitsBox(l.x1, l.y1, l.x2, l.y2, d.ink))).map((d) => d.t.text),
  ).toEqual([]);
  expect(outside(nodes)).toEqual([]);
});

it("a point's number beside its error bar is not pushed past a wide target to the next point's number", () => {
  const nodes = draw({
    kind: "line",
    data: {
      categories: ["Jan", "Feb", "Mar", "Apr", "May", "Jun"],
      series: [
        { name: "Sales", values: [40, 55, 62, 48, 70, 66] },
        { name: "Target", values: [45, 50, 60, 55, 65, 70] },
        { name: "Error", values: [6, 9, 5, 8, 10, 4] },
      ],
    },
    decorations: { pointLabels: true },
  });
  const [may, jun] = ["70", "66"].map((v) => tightBox(texts(nodes, /^label-0-/).find((t) => t.text === v)!));
  expect(jun.x - (may.x + may.w)).toBeGreaterThan(5);
});

it("a point's number stands over its own error bar, not over a target further up that strikes nothing", () => {
  const series = (withTarget: boolean) => [
    { name: "Actual", values: [60, 72, 65, 80] },
    ...(withTarget ? [{ name: "Target", values: [110, 110, 110, 110] }] : []),
    { name: "Error", values: [4, 4, 6, 5] },
  ];
  for (const horizontal of [false, true]) {
    const nodes = draw({
      kind: "line",
      horizontal,
      width: 480,
      height: 300,
      scale: { min: 0, max: 120 },
      data: { categories: ["Jan", "Feb", "Mar", "Apr"], series: series(true) },
      decorations: { segmentLabels: true },
    });
    const ticks = nodes.filter((n): n is LineNode => n.kind === "line" && /^target-/.test(n.name ?? ""));
    expect(ticks).toHaveLength(4);
    const labels = texts(nodes, /^label-/);
    expect(labels).toHaveLength(4);
    labels.forEach((t) => {
      const b = tightBox(t);
      if (horizontal) expect(b.x + b.w).toBeLessThan(ticks[0].x1);
      else expect(b.y).toBeGreaterThan(ticks[0].y1);
    });
  }
});
it("a middle segment's number that a target crosses is not put over the whole stack, or over its total", () => {
  const data = {
    categories: ["Q1", "Q2", "Q3", "Q4", "Q5"],
    series: [
      { name: "A", values: [10, 30, 8, 20, 14] },
      { name: "B", values: [5, 12, 6, 4, 16] },
      { name: "C", values: [12, 8, 3, 15, 6] },
      { name: "Target", values: [12, 36, 9, 22, 38] },
    ],
  };
  expect(outside(draw({ kind: "stacked", data }))).toEqual([]);
  expect(outside(draw({ kind: "stacked", data, width: 240, height: 160, decorations: { totals: true } }))).toEqual([]);
});

it("a radar's ring number stands on the side of the spoke where no outline runs through it", () => {
  const nodes = draw({
    kind: "radar",
    data: {
      categories: ["Strategy", "Data", "Talent", "Process", "Tech", "Culture"],
      series: [{ name: "Today", values: [3, 2, 3, 2, 4, 3] }],
    },
    scale: { min: 0, max: 5 },
  });
  const outline = nodes.find((n): n is PolygonNode => n.name === "series-0")!.points;
  const [two] = texts(nodes, /^tick-2$/);
  const b = tightBox(two);
  const digits = { ...b, y: b.y + b.h * 0.2, h: b.h * 0.6 };
  const hit = outline.some((p, i) => {
    const q = outline[(i + 1) % outline.length];
    return segmentHitsBox(p.x, p.y, q.x, q.y, digits);
  });
  expect(hit).toBe(false);
});

it("a treemap group without a name has no empty band over its tile", () => {
  const nodes = draw({
    kind: "treemap",
    width: 360,
    height: 240,
    data: {
      categories: ["EMEA | Cloud", "EMEA | Lic", "APAC | Cloud", "APAC | Hw", "Other"],
      series: [{ name: "V", values: [60, 40, 45, 30, 25] }],
    },
  });
  const rect = (name: string) => nodes.find((n): n is RectNode => n.kind === "rect" && n.name === name)!;
  expect(rect("tile-4").y - rect("group-2").y).toBeLessThan(3);
});

it("a butterfly is sorted by the size of its bars, whichever sign the left flank is stored with", () => {
  const order = (sign: number) =>
    texts(
      draw({
        kind: "butterfly",
        width: 480,
        height: 300,
        categorySort: "descending",
        data: {
          categories: ["0-19", "20-39", "40-59", "60+"],
          series: [
            { name: "Women", values: [100, 400, 300, 50] },
            { name: "Men", values: [90, 420, 310, 40].map((v) => v * sign) },
          ],
        },
      }),
      /^category-/,
    ).map((t) => t.text);
  expect(order(-1)).toEqual(["20-39", "40-59", "0-19", "60+"]);
  expect(order(-1)).toEqual(order(1));
  // A third row is not drawn, and does not rank.
  const third = draw({
    kind: "butterfly",
    categorySort: "descending",
    data: {
      categories: ["A", "B", "C"],
      series: [
        { name: "Women", values: [10, 20, 30] },
        { name: "Men", values: [12, 22, 28] },
        { name: "Other", values: [100, 1, 1] },
      ],
    },
  });
  expect(texts(third, /^category-/).map((t) => t.text)).toEqual(["C", "B", "A"]);
});
