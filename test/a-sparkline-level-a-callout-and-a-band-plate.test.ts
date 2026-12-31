import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { inkBoxOf } from "../src/core/layout/pie-leaders";
import type { ChartConfig } from "../src/core/types";
import type { LineNode, RectNode, TextNode } from "../src/core/scene";

it("breaks a sparkline's difference level round the last value", () => {
  for (const [values, from, to] of [
    [[23, 90, 30, 60, 23], 0, 4],
    [[10, 90, 23, 60, 23], 4, 2],
  ] as const) {
    const { nodes } = buildChart({
      kind: "line",
      width: 480,
      height: 200,
      data: {
        categories: ["2024", "2025", "2026", "2027", "2028"],
        series: [{ name: "Sales", values: [...values] }],
      },
      decorations: { sparkline: true, difference: { from, to } },
    } as ChartConfig);
    const end = inkBoxOf(nodes.find((n) => n.name === "spark-end-0") as TextNode);
    const levels = nodes.filter((n): n is LineNode => n.kind === "line" && /^diff-level/.test(n.name ?? ""));
    expect(levels.length).toBeGreaterThan(0);
    for (const l of levels) {
      const through = l.y1 > end.y0 && l.y1 < end.y1 && l.x1 < end.x1 && l.x2 > end.x0;
      expect(through, `${values} ${l.name}`).toBe(false);
    }
  }
});

it("leaves a callout where it is for a value line's number that will move away", () => {
  const cfg = {
    kind: "stacked",
    width: 480,
    height: 300,
    title: "Revenue by segment",
    style: { fontSize: 18 },
    data: {
      categories: ["2024", "2025", "2026", "2027", "2028"],
      series: [
        { name: "North", values: [68, 53, 38, 85, 47] },
        { name: "Online", values: [56, 52, 41, 44, 31] },
        { name: "East", values: [44, 78, 76, 86, 43] },
      ],
    },
    decorations: {
      totals: true,
      segmentLabels: true,
      valueLines: [{ mode: "mean" }, { mode: "value", value: 60 }],
      callouts: [
        { text: "Launch", category: 3, series: 0 },
        { text: "FX hit", category: 0 },
      ],
    },
  } as ChartConfig;
  const tail = buildChart(cfg).nodes.find((n) => n.name === "callout-tail-1") as LineNode;
  expect(Math.abs(tail.x2 - tail.x1)).toBeLessThan(1);
});

const plates = (cfg: ChartConfig) => {
  const { nodes } = buildChart(cfg);
  return { nodes, plates: nodes.filter((n): n is RectNode => n.kind === "rect" && /^band-plate/.test(n.name ?? "")) };
};

it("keeps a band's plate off the arrows as well as the text", () => {
  const { nodes, plates: found } = plates({
    kind: "area",
    width: 277,
    height: 190,
    title: "Active users",
    data: {
      categories: ["2021", "2022", "2023", "2024", "2025"],
      series: [
        { name: "Mobile", values: [20, 32, 45, 60, 74] },
        { name: "Desktop", values: [35, 37, 36, 34, 30] },
      ],
    },
    decorations: {
      segmentLabels: false,
      valueAxis: true,
      gridlines: true,
      bands: [{ from: 72.533, to: 85.7098, label: "Target range" }],
      cagr: { from: 0, to: 4 },
      difference: { from: 2, to: 3 },
      callouts: [{ category: 1, text: "One-off effect here" }],
    },
    style: { fontSize: 11 },
  } as ChartConfig);
  const strokes = nodes.filter(
    (n): n is LineNode => n.kind === "line" && /^(?:cagr-line|diff-line|callout-tail)/.test(n.name ?? ""),
  );
  for (const p of found)
    for (const l of strokes)
      for (let k = 0; k <= 200; k++) {
        const x = l.x1 + ((l.x2 - l.x1) * k) / 200;
        const y = l.y1 + ((l.y2 - l.y1) * k) / 200;
        expect(x > p.x && x < p.x + p.w && y > p.y && y < p.y + p.h, l.name).toBe(false);
      }
});

it("keeps a band's name whose plate only meets another label's line spacing", () => {
  const { nodes } = buildChart({
    kind: "stacked",
    horizontal: true,
    width: 480,
    height: 300,
    title: "Revenue by segment",
    style: { fontSize: 18 },
    data: {
      categories: ["2021", "2022", "2023", "2024", "2025", "2026", "2027", "2028"],
      series: [
        { name: "West", values: [62, 71, 47, 72, 46, 60, 87, 23] },
        { name: "Other", values: [31, 46, 58, 50, 26, 46, 89, 86] },
        { name: "Core", values: [50, 66, 20, 63, 53, 26, 88, 42] },
      ],
    },
    decorations: {
      totals: true,
      segmentLabels: true,
      valueLines: [{ mode: "mean" }],
      bands: [{ axis: "y", from: 7, to: 112, label: "Forecast period" }],
      callouts: [
        { text: "New contract signed", category: 7 },
        { text: "Launch", category: 7 },
        { text: "Price change", category: 6, series: 0 },
      ],
    },
  } as ChartConfig);
  expect(nodes.some((n) => n.name === "band-label-0")).toBe(true);
});
