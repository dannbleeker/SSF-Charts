import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { LineNode, PolygonNode, SceneNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import { inkOf } from "./helpers/label-ink";

/**
 * The growth arrow passes over everything drawn between its ends: its own two columns and their numbers, the numbers an error
 * bar or a target's gap has moved, whiskers and target lines. Where a straight line cannot, its lower end comes up.
 */
const chart = (
  kind: ChartConfig["kind"],
  values: number[],
  cagr: [number, number],
  extra: Partial<ChartConfig> = {},
  more: { name: string; values: (number | null)[] }[] = [],
): ChartConfig => ({
  kind,
  width: 480,
  height: 300,
  data: { categories: values.map((_, i) => `C${i}`), series: [{ name: "Rev", values }, ...more] },
  decorations: { totals: true, segmentLabels: true, cagr: { from: cagr[0], to: cagr[1] } },
  ...extra,
});

type Box = { x0: number; y0: number; x1: number; y1: number };
const boxOf = (n: SceneNode): Box | null => {
  const name = n.name ?? "";
  if (n.kind === "text") return /^(label|total|target-gap-label)-/.test(name) && n.text ? inkOf(n) : null;
  if (n.kind === "rect")
    return /^(seg|bar|marker)-/.test(name) ? { x0: n.x, y0: n.y, x1: n.x + n.w, y1: n.y + n.h } : null;
  if (n.kind !== "line" || !/^(error|target)-/.test(name)) return null;
  return { x0: Math.min(n.x1, n.x2), y0: Math.min(n.y1, n.y2), x1: Math.max(n.x1, n.x2), y1: Math.max(n.y1, n.y2) };
};

const struck = (cfg: ChartConfig) => {
  const { nodes } = buildChart(cfg);
  const a = nodes.find((n) => n.name === "cagr-line") as LineNode;
  const on = (b: Box) =>
    Array.from({ length: 801 }, (_, i) => i / 800).some((t) => {
      const [x, y] = [a.x1 + (a.x2 - a.x1) * t, a.y1 + (a.y2 - a.y1) * t];
      return x >= b.x0 - 0.3 && x <= b.x1 + 0.3 && y >= b.y0 - 0.3 && y <= b.y1 + 0.3;
    });
  return nodes.flatMap((n) => {
    const b = boxOf(n);
    return b && on(b) ? [n.kind === "text" ? `"${(n as TextNode).text}"` : n.name] : [];
  });
};

const rising = [54, 58, 62, 66, 70, 74, 77, 80];
const cases: [string, ChartConfig][] = [
  ["a steep fall to the next column", chart("stacked", [100, 40, 100], [0, 1])],
  ["a steep fall among eight", chart("stacked", [193, 92, 182, 73, 84, 192, 154, 73], [0, 1])],
  ["a rise that slows", chart("stacked", [111, 122, 160, 165, 181, 189, 193, 195], [0, 7])],
  ["an even rise", chart("stacked", rising, [0, 7])],
  ["a fall, clustered", chart("clustered", [100, 60, 40], [0, 1])],
  ["a fall from a peak on a line", chart("line", [953, 658, 2451, 1035], [2, 3])],
  [
    "numbers over error bars",
    chart("stacked", [100, 120, 110, 150, 170], [1, 2], { width: 720, height: 400 }, [
      { name: "Error", values: [10, 12, 10, 15, 20] },
    ]),
  ],
  [
    "points over error bars",
    chart("line", [100, 120, 110, 150, 170], [0, 4], {}, [{ name: "Error", values: [10, 12, 10, 15, 20] }]),
  ],
  [
    "a waterfall's gaps to its targets",
    chart("waterfall", [100, 20, -10, 40, 20], [0, 4], {}, [{ name: "Target", values: [110, 130, 140, 160, 150] }]),
  ],
  [
    "more than the chart has room for",
    chart("stacked", [55, 18, 124, 64, 127], [1, 4], { width: 320, height: 200 }, [
      { name: "Target", values: [70, 33, 139, 79, 142] },
    ]),
  ],
];

describe("the growth arrow passes over everything between its ends", () => {
  it.each(cases)("%s", (_, cfg) => {
    expect(struck(cfg)).toEqual([]);
  });

  it("ends over a violin's outline", () => {
    const base = sampleConfig("violin");
    const { nodes } = buildChart({ ...base, decorations: { cagr: { from: 0, to: 2 } } });
    const a = nodes.find((n) => n.name === "cagr-line") as LineNode;
    const shape = nodes.find((n) => n.kind === "polygon" && n.name === "violin-2") as PolygonNode;
    const over = shape.points.filter((p) => p.x <= a.x2);
    expect(over.length).toBeGreaterThan(3);
    for (const p of over) expect(a.y1 + ((a.y2 - a.y1) * (p.x - a.x1)) / (a.x2 - a.x1)).toBeLessThan(p.y);
  });

  it.each([
    [[100, 40, 100], 1],
    [[193, 92, 182, 73], 1],
    [[40, 100, 100], -1],
  ] as const)("still points the way the values go: %j", (values, down) => {
    const a = buildChart(chart("stacked", [...values], [0, 1])).nodes.find((n) => n.name === "cagr-line") as LineNode;
    expect(Math.sign(a.y2 - a.y1)).toBe(down);
    expect(Math.abs(a.y2 - a.y1)).toBeGreaterThan(20);
  });

  it("takes no room where an end is blank and no arrow is drawn", () => {
    const top = (cagr: boolean) => {
      const cfg = chart("stacked", [10, 20, 30, 40], [1, 2], { title: "T" });
      cfg.data.series[0].values = [10, 20, null, 40];
      cfg.decorations = cagr ? { cagr: { from: 1, to: 2 } } : {};
      return (buildChart(cfg).nodes.find((n) => n.name === "seg-0-3") as { y: number }).y;
    };
    expect(top(true)).toBe(top(false));
  });
});
