import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { buildKpiTile, buildProcessFlow } from "../src/core/elements";
import { layoutColumns } from "../src/core/layout/column";
import { layoutLine } from "../src/core/layout/line";
import { DEFAULT_DECOR, resolveStyle } from "../src/core/style";
import type { SceneNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

const QUARTERS = ["Q1", "Q2", "Q3", "Q4"];
const build = (cfg: Partial<ChartConfig>) =>
  buildChart({ width: 480, height: 280, ...cfg } as ChartConfig).nodes as SceneNode[];
const text = (nodes: SceneNode[], name: string) => {
  const n = nodes.find((m) => m.name === name);
  return n?.kind === "text" ? n : undefined;
};
const mixed = [
  { name: "A", values: [10, 12, 9, 14] },
  { name: "B", values: [-6, -3, -8, -2] },
  { name: "C", values: [4, 5, 6, 7] },
];

it.each([
  ["stacked", layoutColumns],
  ["area", layoutLine],
] as const)("a %s series with values under zero ends at its own far edge, not at the sum of all", (kind, layout) => {
  const cfg = { kind, width: 480, height: 280, data: { categories: QUARTERS, series: mixed } } as ChartConfig;
  const { anchors } = layout(cfg, resolveStyle(undefined), { ...DEFAULT_DECOR });
  expect(anchors.seriesLevels![0]).toEqual([10, -6, 14]);
});

const ranks = {
  kind: "line" as const,
  data: {
    categories: QUARTERS,
    series: [
      { name: "A", values: [1, 2, null, 4] },
      { name: "B", values: [3, 1, 2, 2] },
      { name: "C", values: [2, 3, 1, 1] },
    ],
  },
};

it("a callout on a rank that is blank stays on the chart", () => {
  const nodes = build({ ...ranks, decorations: { bump: true, callouts: [{ category: 2, series: 0, text: "gone" }] } });
  const tail = nodes.find((n) => n.name === "callout-tail-0");
  const c = nodes.find((n) => n.name === "bump-marker-2-2");
  if (tail?.kind !== "line" || c?.kind !== "ellipse") throw new Error("no tail or no marker");
  for (const y of [tail.y1, tail.y2]) expect(y).toBeGreaterThan(0);
  // The highest mark there: rank 1.
  expect(Math.min(Math.abs(tail.y1 - c.cy), Math.abs(tail.y2 - c.cy))).toBeLessThan(8);
});

it("a value line past the ranks of a bump chart is not drawn, one among them is", () => {
  const lines = (value: number) =>
    build({ ...ranks, decorations: { bump: true, valueLines: [{ mode: "value", value }] } }).filter((n) =>
      /^value-line/.test(n.name ?? ""),
    ).length;
  expect(lines(50)).toBe(0);
  expect(lines(2)).toBe(2);
});

it.each([
  ["bump", ranks],
  [
    "slope",
    {
      kind: "line" as const,
      data: {
        categories: ["2020", "2024"],
        series: [
          { name: "A", values: [10, 14] },
          { name: "B", values: [13, 12] },
        ],
      },
    },
  ],
] as const)("the growth arrow of a %s chart runs under the period names", (mode, cfg) => {
  const last = cfg.data.categories.length - 1;
  const nodes = build({ ...cfg, decorations: { [mode]: true, cagr: { from: 0, to: last } } } as Partial<ChartConfig>);
  const arrow = nodes.find((n) => n.name === "cagr-line");
  const names = nodes.filter((n) => n.kind === "text" && (cfg.data.categories as readonly string[]).includes(n.text));
  expect(names.length).toBe(last + 1);
  if (arrow?.kind !== "line") throw new Error("no arrow");
  for (const n of names) {
    if (n.kind !== "text") continue;
    const foot = n.y + n.h / 2 + n.fontSize * 0.6;
    expect(Math.min(arrow.y1, arrow.y2)).toBeGreaterThan(foot);
    expect(text(nodes, "cagr-label")!.y).toBeGreaterThanOrEqual(n.y + n.h / 2);
  }
});

it("a cascade stage too low for any text has its name and number over it", () => {
  const nodes = build({
    kind: "cascade",
    data: { categories: ["Total", "Answered", "Escalated"], series: [{ name: "n", values: [12000, 9000, 120] }] },
  });
  const bar = nodes.find((n) => n.name === "stage-2");
  const name = text(nodes, "stage-label-2-0");
  expect(name?.text).toBe("Escalated 120");
  if (bar?.kind !== "rect") throw new Error("no bar");
  expect(name!.y + name!.h).toBeLessThanOrEqual(bar.y + 0.01);
  expect(bar.h).toBeLessThan(12);
});

it("a period stands under the same period in every row of a table of sparklines", () => {
  const nodes = build({
    kind: "line",
    multiples: { columns: 1 },
    decorations: { sparkline: true },
    data: {
      categories: QUARTERS,
      series: [
        { name: "Revenue in Denmark", values: [1, 2, 3, 4] },
        { name: "Cost", values: [1000, 1200, 900, 1100000] },
        { name: "FTE", values: [3, 2, 2, 1] },
      ],
    },
  });
  const strokes = nodes.filter((n) => n.kind === "line" && /spark-/.test(n.name ?? "")) as { x1: number; x2: number }[];
  const starts = strokes.map((n) => Math.round(n.x1 * 100));
  expect(strokes).toHaveLength(9);
  expect(new Set(starts).size).toBe(3);
});

it("a sparkline series of one value is a dot, beside another series", () => {
  const nodes = build({
    kind: "line",
    decorations: { sparkline: true },
    data: {
      categories: QUARTERS,
      series: [
        { name: "A", values: [1, 3, 2, 4] },
        { name: "B", values: [null, 2, null, null] },
      ],
    },
  });
  expect(nodes.filter((n) => n.kind === "ellipse")).toHaveLength(1);
});

it("a thin sunburst slice is named where there is room, and a long name gives way to its number", () => {
  const flat = (names: string[], values: number[]) =>
    build({ kind: "sunburst", data: { categories: names, series: [{ name: "n", values }] } });
  const nodes = flat(["Alpha", "Beta", "Tiny"], [500, 300, 12]);
  expect(text(nodes, "label-2")?.text).toBe("Tiny 12");
  const long = flat(["Alpha", "The northern division of the whole company and more"], [500, 300]);
  expect(text(long, "label-1")?.text).toMatch(/… 300$/);
});

it("a calendar whose days are all one value has the number of its colour", () => {
  const nodes = build({
    kind: "heatmap",
    heatmap: { calendar: true },
    data: {
      categories: Array.from({ length: 40 }, (_, i) => new Date(Date.UTC(2026, 0, 1 + i)).toISOString().slice(0, 10)),
      series: [{ name: "n", values: Array.from({ length: 40 }, () => 5) }],
    },
  });
  expect(text(nodes, "legend-min")?.text).toMatch(/^5/);
});

it("a Mekko's totals stay on the chart", () => {
  const nodes = build({ kind: "mekko", data: { categories: QUARTERS, series: mixed.filter((s) => s.name !== "B") } });
  for (const c of [0, 1, 2, 3]) {
    const n = text(nodes, `total-${c}`)!;
    expect(n.x).toBeGreaterThanOrEqual(0);
    expect(n.x + n.w).toBeLessThanOrEqual(480);
  }
});

it.each([
  ["£(5) vs LY", true],
  ["(5) vs LY", true],
  ["LTM (12 months)", false],
])("a KPI change of %s falls: %s", (delta, falls) => {
  const arrow = buildKpiTile({ value: "£95", delta }).nodes.some((n) => n.kind === "arrowhead");
  expect(arrow).toBe(falls);
});

it("a process flow's description leaves the blank steps out", () => {
  expect(buildProcessFlow(["Plan", " ", "Ship"], 1).desc).toBe("Process flow: Plan, Ship.");
});
