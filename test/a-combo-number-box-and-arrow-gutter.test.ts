import { describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { textWidth, type SceneNode, type TextNode } from "../src/core/scene";
import { stateFromConfig } from "../src/taskpane/pane-state";
import type { ChartConfig } from "../src/core/types";

const boxed = vi.hoisted(() => ({ calls: 0 }));
vi.mock("../src/core/layout/step-off", async (load) => {
  const real = await load<typeof import("../src/core/layout/step-off")>();
  return {
    ...real,
    lineBox: (l: Parameters<typeof real.lineBox>[0]) => {
      boxed.calls++;
      return real.lineBox(l);
    },
  };
});

const texts = (nodes: SceneNode[], name: RegExp) =>
  nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text && name.test(n.name ?? ""));

/** Where a label's ink is, from its box and alignment. */
function ink(n: TextNode) {
  const w = textWidth(String(n.text), n.fontSize);
  const x = n.align === "right" ? n.x + n.w - w : n.align === "center" ? n.x + (n.w - w) / 2 : n.x;
  return { x, w, y: n.y + n.h / 2 - n.fontSize * 0.36, h: n.fontSize * 0.72 };
}

const through = (a: TextNode, b: TextNode) => {
  const [p, q] = [ink(a), ink(b)];
  return p.x < q.x + q.w - 1 && q.x < p.x + p.w - 1 && p.y < q.y + q.h - 1 && q.y < p.y + p.h - 1;
};

const combo = (over: Record<string, unknown>) =>
  ({
    kind: "combo",
    width: 640,
    height: 360,
    secondaryAxis: true,
    numberFormat: { suffix: " DKK" },
    style: { fontSize: 10 },
    data: {
      categories: ["A", "B", "C", "D", "E"],
      series: [
        { name: "Sales", values: [40, 55, 35, 60, 50] },
        { name: "Margin", type: "line", values: [900e6, 440e6, 440e6, 190e6, 100e6] },
      ],
    },
    decorations: { segmentLabels: true },
    ...over,
  }) as ChartConfig;

describe("a combo line's number has a box as wide as its ink", () => {
  it("keeps long numbers off one another on an upright chart", () => {
    const said = texts(buildChart(combo({})).nodes, /^combo-label-/);
    expect(said.length).toBeGreaterThan(3);
    for (const n of said) expect(n.w).toBeGreaterThanOrEqual(textWidth(String(n.text), n.fontSize));
    said.forEach((a, i) => said.slice(i + 1).forEach((b) => expect(through(a, b), `${a.text} ${b.text}`).toBe(false)));
  });

  it("draws every number sideways where there is room", () => {
    expect(texts(buildChart(combo({ horizontal: true })).nodes, /^combo-label-/)).toHaveLength(5);
  });
});

describe("the second axis stands clear of a difference arrow", () => {
  const cases: [string, ChartConfig][] = [];
  for (const n of [2, 3, 6])
    for (const gapWidth of [50, 150, 500])
      cases.push([
        `${n} columns, gap ${gapWidth}`,
        {
          kind: "combo",
          width: 480,
          height: 540,
          secondaryAxis: true,
          gapWidth,
          style: { fontSize: 24 },
          data: {
            categories: Array.from({ length: n }, (_, i) => `C${i}`),
            series: [
              { name: "A", values: Array.from({ length: n }, (_, i) => 77000000 - i * 9000000) },
              { name: "M", type: "line", values: Array.from({ length: n }, (_, i) => (i ? 1500000000 : 29)) },
            ],
          },
          decorations: { difference: { from: 0, to: n - 1 }, seriesLabels: false },
        } as ChartConfig,
      ]);

  it.each(cases)("%s", (_, cfg) => {
    const { nodes } = buildChart(cfg);
    const arrow = nodes.find((x) => x.kind === "line" && x.name === "diff-line") as { x1: number } | undefined;
    expect(arrow).toBeDefined();
    for (const t of texts(nodes, /^secondary-axis$/)) expect(ink(t).x).toBeGreaterThanOrEqual(arrow!.x1 + 3.9);
  });
});

it("keeps a line chart's numbers off the value axis's numbers", () => {
  const { nodes } = buildChart({
    kind: "line",
    width: 480,
    height: 300,
    style: { fontSize: 12 },
    data: {
      categories: ["A", "B", "C", "D", "E", "F", "G", "H"],
      series: [
        { name: "Sales", values: [86000, -6000, 195000, -22000, 36000, 184000, 62000, -79000] },
        { name: "Costs", values: [136000, -69000, 132000, -32000, 60000, -51000, 40000, 57000] },
      ],
    },
    decorations: { valueAxis: true, segmentLabels: true, cagr: { from: 0, to: 7 } },
  } as ChartConfig);
  for (const a of texts(nodes, /^label-\d/))
    for (const b of texts(nodes, /^value-axis/)) expect(through(a, b), `${a.text} on ${b.text}`).toBe(false);
});

it("does not count struck column numbers past its budget", async () => {
  // Loaded afresh, so the counting `lineBox` above is the one the combo takes.
  vi.resetModules();
  const fresh = (await import("../src/core/chart")).buildChart;
  const series = Array.from({ length: 40 }, (_, s) => ({
    name: `S${s}`,
    values: Array.from({ length: 40 }, (_, i) => ((i * 7 + s * 13) % 31) - 10),
    ...(s % 2 ? { type: "line" as const } : {}),
  }));
  const cfg = {
    kind: "combo",
    width: 7199,
    height: 7199,
    secondaryAxis: true,
    style: { fontSize: 6 },
    data: { categories: Array.from({ length: 40 }, (_, i) => `C${i}`), series },
    decorations: { segmentLabels: true },
  } as ChartConfig;
  // The control: a small chart is counted, so the count below means something.
  boxed.calls = 0;
  fresh(combo({}));
  expect(boxed.calls).toBeGreaterThan(0);
  boxed.calls = 0;
  fresh(cfg);
  expect(boxed.calls).toBe(0);
});

it("puts a waterfall's total mark on a row that had nothing typed there", () => {
  const state = stateFromConfig({
    kind: "waterfall",
    data: {
      categories: ["A", "B", "C"],
      series: [
        { name: "a", values: [10, 5, 7] },
        { name: "b", values: [1, 2, 0] },
      ],
    },
    waterfall: { totalIndices: [2] },
  } as ChartConfig);
  expect(state.sheet.cells[1][3]).toBe("7");
  expect(state.sheet.cells[2][3]).toBe("e");
});

it.each(["stacked", "waterfall"] as const)(
  "ends the zero line before the second axis's number on %s columns",
  (columns) => {
    const { nodes } = buildChart({
      kind: "combo",
      width: 600,
      height: 420,
      secondaryAxis: true,
      combo: { columns },
      data: {
        categories: ["A", "B", "C"],
        series: [
          { name: "S", values: [40, 43, 46] },
          { name: "T", values: [10, 11, 12] },
          { name: "L", type: "line", values: [20, 25, 30] },
        ],
      },
      decorations: { seriesLabels: false },
    } as ChartConfig);
    const base = nodes.find((n) => n.kind === "line" && n.name === "baseline") as { x2: number; y1: number };
    const ticks = texts(nodes, /^secondary-axis$/);
    const level = ticks.filter((t) => t.y < base.y1 && base.y1 < t.y + t.h);
    expect(level.length).toBeGreaterThan(0);
    for (const t of level) expect(base.x2).toBeLessThanOrEqual(ink(t).x);
  },
);
