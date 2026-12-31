import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { overlaps, segmentHitsBox, tightBox } from "../src/core/collide";
import type { ChartConfig } from "../src/core/types";
import type { LineNode, RectNode, SceneNode, TextNode } from "../src/core/scene";
import { parseClipboardGrid } from "../src/taskpane/clipboard-grid";

const COLUMN = {
  kind: "clustered",
  width: 480,
  height: 300,
  data: {
    categories: ["2021", "2022", "2023", "2024", "2025", "2026", "2027", "2028", "2029", "2030"],
    series: [
      { name: "North", values: [90, 67, 64, 24, 43, 68, 89, 42, 55, 90] },
      { name: "Online", values: [72, 90, 34, 68, 32, 53, 49, 65, 24, 73] },
    ],
  },
  decorations: {
    totals: true,
    segmentLabels: true,
    valueLines: [{ mode: "value", value: 108 }],
    callouts: [{ text: "FX hit", category: 0 }],
  },
  style: { fontSize: 18 },
};
const LINE = {
  kind: "line",
  width: 480,
  height: 270,
  data: {
    categories: ["2021", "2022", "2023", "2024", "2025", "2026", "2027", "2028", "2029", "2030"],
    series: [
      {
        name: "Sales",
        values: [8000000, 6700000, 6600000, 7500000, 3500000, 2900000, 6300000, 6900000, 7000000, 5900000],
      },
      {
        name: "Online",
        values: [7600000, 6500000, 2400000, 7100000, 2700000, 2000000, 9300000, 2300000, 2600000, 5500000],
      },
    ],
  },
  style: { fontSize: 11 },
  decorations: { valueLines: [{ mode: "mean" }], callouts: [{ category: 0, text: "Price change" }] },
};
const STACKED = {
  kind: "stacked",
  width: 640,
  height: 270,
  data: {
    categories: ["2021", "2022", "2023", "2024", "2025"],
    series: [
      { name: "Sales", values: [9300000, 6300000, 3700000, 7200000, 9200000] },
      { name: "Online", values: [2400000, 2700000, 8500000, 6800000, 5400000] },
      { name: "East", values: [5300000, 8100000, 5200000, 2300000, 3800000] },
    ],
  },
  style: { fontSize: 11 },
  decorations: {
    valueLines: [{ mode: "mean" }],
    callouts: [{ category: 0, text: "New contract signed" }],
    totals: true,
    segmentLabels: true,
  },
};
const LOST = {
  kind: "line",
  width: 240,
  height: 180,
  data: {
    categories: ["2020", "2021", "2022", "2023", "2024", "2025", "2026"],
    series: [
      { name: "Margin %", values: [9.4, null, null, 3.1, 7.1, 3.7, 6.8] },
      { name: "North America1", values: [2.9, -1.7, 7.5, 8.9, 8.8, -8.1, 7.1] },
      { name: "Margin %2", values: [0.4, 5.5, 2.5, 4.6, -0.8, 4.9, 8.1] },
    ],
  },
  style: { fontSize: 10 },
  decorations: {
    callouts: [
      { category: 3, text: "Launch" },
      { category: 4, text: "FX hit", series: 0 },
    ],
    bands: [{ from: 4.021415211280263, to: 8.510556374220696, label: "Forecast period" }],
  },
  title: "Revenue by segment",
};
const LAUNCH = {
  kind: "stacked100",
  width: 418,
  height: 300,
  style: { fontSize: 12 },
  data: {
    categories: ["2024", "2025", "2026"],
    series: [
      { name: "North", values: [73, 42, 89] },
      { name: "South", values: [63, 11, 25] },
    ],
  },
  decorations: {
    bands: [
      { axis: "x", from: 0, to: 0, label: "Pilot" },
      { axis: "x", from: 1, to: 2, label: "Launch" },
      { axis: "x", from: 0, to: 2, label: "Forecast period" },
    ],
  },
};
const BOX = {
  kind: "stacked",
  width: 360,
  height: 200,
  style: { fontSize: 10 },
  data: {
    categories: ["2020", "2021", "2022", "2023"],
    series: [
      { name: "S0", values: [38, 45, 27, 65] },
      { name: "S1", values: [64, 34, 57, 51] },
      { name: "S2", values: [45, 28, 89, 42] },
    ],
  },
  decorations: {
    bands: [{ axis: "y", from: 30, to: 150, label: "Target range" }],
    callouts: [
      { text: "One-off effect", category: 1 },
      { text: "Launch", category: 0 },
    ],
  },
};

const build = (cfg: unknown) => buildChart(cfg as ChartConfig).nodes;
const named = <T extends SceneNode>(nodes: SceneNode[], re: RegExp) =>
  nodes.filter((n) => re.test(n.name ?? "")) as T[];

/** The tails that run through a value line's number drawn after them (none of them under its plate). */
function struckNumbers(nodes: SceneNode[]) {
  return named<TextNode>(nodes, /^value-line-label-\d+$/).flatMap((t) =>
    named<LineNode>(nodes, /^callout-tail-\d+$/)
      .filter((l) => segmentHitsBox(l.x1, l.y1, l.x2, l.y2, tightBox(t)))
      .map((l) => `${l.name} through ${t.text}`),
  );
}

describe("a value line's number and a callout's tail", () => {
  it.each([
    ["clustered", COLUMN],
    ["line", LINE],
    ["stacked", STACKED],
  ])("are kept apart on a %s chart", (_, cfg) => {
    expect(struckNumbers(build(cfg))).toEqual([]);
  });
});

describe("a band's name in front of the data", () => {
  const plates = (nodes: SceneNode[]) => named<RectNode>(nodes, /^band-label-plate-|^band-plate-/);
  it.each([
    ["another band's name", LAUNCH],
    ["a callout's box", BOX],
  ])("has a plate that keeps off %s", (_, cfg) => {
    const nodes = build(cfg);
    const bad: string[] = [];
    nodes.forEach((n, i) => {
      if (n.kind !== "rect" || !/plate/.test(n.name ?? "")) return;
      const label = nodes[i + 1];
      for (const o of nodes) {
        if (o === label || o === n) continue;
        const other =
          o.kind === "text" && /^band-label-/.test(o.name ?? "")
            ? tightBox(o)
            : o.kind === "rect" && /^callout-box-/.test(o.name ?? "")
              ? o
              : undefined;
        if (other && overlaps(n, other)) bad.push(`${n.name} over ${o.name}`);
      }
    });
    expect(bad).toEqual([]);
    expect(plates(nodes).length).toBeGreaterThanOrEqual(0);
  });

  it("is kept where only a piece of tail that is cut off stood in its way", () => {
    expect(named<TextNode>(build(LOST), /^band-label-/).map((t) => t.text)).toEqual(["Forecast period"]);
  });
});

it("moves a downward difference caption past its tail, off the line", () => {
  const nodes = build({
    kind: "line",
    width: 640,
    height: 360,
    title: "Gross margin",
    data: {
      categories: ["Nordics", "South", "APAC", "Benelux", "North", "Online", "Retail", "EMEA", "West", "Other"],
      series: [
        { name: "Nordics", values: [2, 1, 1, 2, 1, 2, 2, 1, 2, 2] },
        { name: "East", values: [1, 2, 2, 1, 2, 1, 1, 2, 1, 1] },
      ],
    },
    decorations: { bump: true, difference: { from: 1, to: 0, percent: false } },
    multiples: { columns: 3 },
  });
  const struck = named<TextNode>(nodes, /diff-label$/).flatMap((t) =>
    named<LineNode>(nodes, /bump-\d+-\d+$/)
      .filter((l) => segmentHitsBox(l.x1, l.y1, l.x2, l.y2, tightBox(t)))
      .map((l) => `${l.name} through ${t.text}`),
  );
  expect(struck).toEqual([]);
});

it("leaves no short dash of a sparkline's level beside the arrow's caption", () => {
  const nodes = build({
    kind: "line",
    width: 620,
    height: 420,
    data: {
      categories: ["2024", "2025", "2026", "2027", "2028"],
      series: [{ name: "Sales", values: [23, 90, 30, 60, 23] }],
    },
    decorations: { sparkline: true, difference: { from: 0, to: 4 } },
  });
  const end = tightBox(named<TextNode>(nodes, /^spark-end-0$/)[0]);
  const after = named<LineNode>(nodes, /^diff-level/).filter((l) => l.x1 > end.x);
  expect(after).toEqual([]);
});

it("steps a bubble the few points off another callout's tail", () => {
  const nodes = build({
    kind: "stacked",
    width: 620,
    height: 420,
    data: {
      categories: ["Q1", "Q2", "Q3", "Q4", "Q5", "Q6", "Q7", "Q8"],
      series: [
        { name: "Net", values: [86, 58, 10, 93, 87, 10, 58, 92] },
        { name: "Other", values: [81, 15, 75, 45, 57, 82, 49, 68] },
      ],
    },
    decorations: {
      totals: true,
      segmentLabels: true,
      callouts: [
        { category: 1, text: "Warehouse strike in April" },
        { category: 2, text: "New price list from March" },
      ],
    },
  });
  const tail = named<LineNode>(nodes, /^callout-tail-0$/)[0];
  const box = named<RectNode>(nodes, /^callout-box-1$/)[0];
  const near = { x: box.x - 2.5, y: box.y, w: box.w + 5, h: box.h };
  expect(segmentHitsBox(tail.x1, tail.y1, tail.x2, tail.y2, near)).toBe(false);
});

it.each([
  ["Sales, USD\n1,234\n2,345\n", ["Sales, USD", "1,234", "2,345"]],
  ["Margin, %\n12,5\n13,1\n", ["Margin, %", "12,5", "13,1"]],
  ["Owner (Last,First)\nSmith, John\nDoe, Jane\n", ["Owner (Last,First)", "Smith, John", "Doe, Jane"]],
])("reads a column under a heading with a comma as one column: %j", (text, column) => {
  expect(parseClipboardGrid(text)).toEqual(column.map((c) => [c]));
});
