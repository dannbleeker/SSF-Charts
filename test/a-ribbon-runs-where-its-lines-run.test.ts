import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import type { RectNode, LineNode, SceneNode } from "../src/core/scene";

const banded = (extra: Partial<ChartConfig>): ChartConfig => ({
  kind: "line",
  width: 420,
  height: 260,
  data: {
    categories: ["a", "b", "c"],
    series: [
      { name: "Forecast", values: [10, 1000, 100000] },
      { name: "Band low", values: [8, 800, 80000] },
      { name: "Band high", values: [12, 1200, 120000] },
    ],
  },
  ...extra,
});
const rects = (nodes: SceneNode[], prefix: string) =>
  nodes.filter((n): n is RectNode => n.kind === "rect" && !!n.name?.startsWith(prefix));
const lines = (nodes: SceneNode[]) =>
  nodes.filter((n): n is LineNode => n.kind === "line" && !!n.name?.startsWith("line-0-"));
/** The line's height at `x`. */
const at = (ls: LineNode[], x: number) => {
  const l = ls.find((n) => Math.min(n.x1, n.x2) <= x && x <= Math.max(n.x1, n.x2) && n.x1 !== n.x2)!;
  return l.y1 + ((l.y2 - l.y1) * (x - l.x1)) / (l.x2 - l.x1);
};
const surrounds = (cfg: ChartConfig) => {
  const { nodes } = buildChart(cfg);
  const slabs = rects(nodes, "band-ribbon");
  expect(slabs.length).toBeGreaterThan(0);
  for (const s of slabs) {
    const y = at(lines(nodes), s.x + (s.w - 0.5) / 2);
    expect(y, s.name).toBeGreaterThanOrEqual(s.y - 1.5);
    expect(y, s.name).toBeLessThanOrEqual(s.y + s.h + 1.5);
  }
};

describe("a confidence band surrounds its line", () => {
  it("on a logarithmic axis", () => surrounds(banded({ logScale: true })));
  it("on a stepped line", () => surrounds(banded({ decorations: { stepped: "after" } })));
  it("on a smooth line", () => surrounds(banded({ decorations: { smooth: true } })));
  it("over a bridged gap", () => {
    const cfg = banded({ decorations: { bridgeGaps: true } });
    for (const s of cfg.data.series) s.values[1] = null;
    surrounds(cfg);
  });
});

it("an area sparkline draws every series' line over every fill", () => {
  const { nodes } = buildChart({
    kind: "area",
    width: 240,
    height: 50,
    data: {
      categories: ["a", "b", "c"],
      series: [
        { name: "Low", values: [5, 8, 6] },
        { name: "High", values: [20, 22, 25] },
      ],
    },
    decorations: { sparkline: true },
  });
  const fills = nodes.map((n, i) => (n.name?.startsWith("spark-fill-") ? i : -1));
  const first = nodes.findIndex((n) => n.kind === "line" && n.name?.startsWith("spark-"));
  expect(Math.max(...fills)).toBeLessThan(first);
});

it("a scatter's colour ramp is mixed toward the slide its light ink implies", () => {
  const cfg = (background: string): ChartConfig => ({
    kind: "scatter",
    width: 480,
    height: 300,
    data: {
      categories: ["A", "B"],
      series: [
        { name: "X", values: [1, 2] },
        { name: "Y", values: [4, 2] },
        { name: "Color", values: [0, 10] },
      ],
    },
    style: { background, text: "#f5f5f5" },
  });
  const low = (c: ChartConfig) =>
    (buildChart(c).nodes.find((n) => n.kind === "ellipse" && n.name !== undefined) as { fill: string }).fill;
  expect(low(cfg("transparent"))).toBe(low(cfg("#10151c")));
});

it("a logarithmic line draws no difference arrow to a point it does not have", () => {
  const { nodes } = buildChart({
    kind: "line",
    width: 420,
    height: 260,
    logScale: true,
    data: { categories: ["a", "b", "c"], series: [{ name: "S", values: [10, 100, 0] }] },
    decorations: { difference: { from: 0, to: 2 } },
  });
  expect(nodes.filter((n) => n.name?.startsWith("diff"))).toEqual([]);
});
