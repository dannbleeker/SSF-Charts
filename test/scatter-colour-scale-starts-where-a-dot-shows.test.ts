import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { tightBox } from "../src/core/collide";
import { contrastRatio } from "../src/core/color";
import { lineMeetsBox } from "../src/core/layout/line-labels";
import type { ChartConfig } from "../src/core/types";

const data = {
  categories: ["A", "B", "C"],
  series: [
    { name: "X", values: [1, 2, 3] },
    { name: "Y", values: [1, 2, 3] },
    { name: "Color", values: [5, 20, 34] },
  ],
};

/** The lowest values were drawn in a tint with a contrast of 1.1 to the white slide: the names stood there with no dot. */
it("the lowest value of a colour scale is a dot that can be seen", () => {
  const { nodes } = buildChart({
    kind: "scatter",
    width: 480,
    height: 300,
    data,
  } as ChartConfig);
  const fills = nodes.flatMap((n) => (n.kind === "ellipse" && n.fill ? [n.fill] : []));
  expect(new Set(fills).size).toBe(3);
  for (const fill of fills) expect(contrastRatio(fill, "#ffffff")).toBeGreaterThan(1.5);
});

it("the numbers under the colour bar end over the plot's top edge", () => {
  const { nodes } = buildChart({ kind: "scatter", width: 480, height: 300, data } as ChartConfig);
  const top = Math.min(
    ...nodes.flatMap((n) => (n.kind === "line" && /^y-axis-line$/.test(n.name ?? "") ? [n.y1, n.y2] : [])),
  );
  expect(Number.isFinite(top)).toBe(true);
  for (const n of nodes)
    if (n.kind === "text" && /^color-legend-m/.test(n.name ?? ""))
      expect(n.y + n.h / 2 + n.fontSize / 2).toBeLessThan(top);
});

it("a band's name can be read on the band's own colour", () => {
  const { nodes } = buildChart({
    kind: "scatter",
    width: 480,
    height: 300,
    data,
    style: { background: "#101820", text: "#ffffff", mutedText: "#c8c8c8" },
    decorations: { bands: [{ axis: "y", from: 1, to: 2, label: "Goal", color: "#f2f1ec" }] },
  } as never);
  const name = nodes.find((n) => n.name === "band-label-0");
  expect(name?.kind === "text" && contrastRatio(name.color, "#f2f1ec")).toBeGreaterThan(3);
});

it("on a dark slide the scale starts at the dark end", () => {
  const background = "#101820";
  const { nodes } = buildChart({ kind: "scatter", width: 480, height: 300, data, style: { background } } as never);
  const fill = (i: number) =>
    nodes.flatMap((n) => (n.kind === "ellipse" && n.name === `point-${i}` ? [n.fill] : []))[0]!;
  expect(contrastRatio(fill(0), background)).toBeGreaterThan(1.5);
  expect(contrastRatio(fill(0), background)).toBeLessThan(contrastRatio(fill(2), background));
});

it("the caption of a curved trend stands clear of the curve", () => {
  const ys = [30, 16, 8, 5, 6, 12, 22, 38];
  for (const [width, height] of [
    [480, 300],
    [960, 540],
  ]) {
    const { nodes } = buildChart({
      kind: "scatter",
      width,
      height,
      data: {
        categories: ys.map((_, i) => String(i + 1)),
        series: [
          { name: "X", values: ys.map((_, i) => i + 1) },
          { name: "Y", values: ys },
          { name: "Trend", values: [1] },
        ],
      },
      scatter: { trendDegree: 2 },
    } as never);
    const caption = nodes.find((n) => n.name === "trend-stats");
    if (caption?.kind !== "text") throw new Error("no caption");
    const curve = nodes.filter((n) => n.kind === "line" && /^trend-seg-/.test(n.name ?? ""));
    expect(curve).toHaveLength(40);
    expect(curve.some((n) => n.kind === "line" && lineMeetsBox(n, tightBox(caption)))).toBe(false);
  }
});

/** "1,234,567" and "9,876,543" were printed over each other under the 90 points of the colour bar. */
it("the two ends of the colour scale do not meet", () => {
  const { nodes } = buildChart({
    kind: "scatter",
    width: 480,
    height: 300,
    style: { fontSize: 16 },
    data: { ...data, series: [data.series[0], data.series[1], { name: "Color", values: [1234567, 5e6, 9876543] }] },
  } as ChartConfig);
  const [lo, hi] = ["min", "max"].map((end) => {
    const n = nodes.find((m) => m.name === `color-legend-${end}`)!;
    if (n.kind !== "text") throw new Error("no text");
    return tightBox(n);
  });
  expect(lo.x + lo.w).toBeLessThanOrEqual(hi.x);
});

it("the name of the colour scale is whole at a large font", () => {
  for (const fontSize of [10, 18, 20]) {
    const { nodes } = buildChart({
      kind: "scatter",
      width: 720,
      height: 405,
      style: { fontSize },
      data: { ...data, series: [data.series[0], data.series[1], { name: "Colour", values: [5, 20, 34] }] },
    } as ChartConfig);
    expect(nodes).toContainEqual(expect.objectContaining({ name: "color-legend-title", text: "Colour" }));
  }
});

it("a band with no colour of its own shows over every quadrant", () => {
  const { nodes } = buildChart({
    kind: "scatter",
    width: 480,
    height: 300,
    data: { ...data, series: data.series.slice(0, 2) },
    decorations: { quadrants: { x: 2, y: 2 }, bands: [{ axis: "y", from: 1, to: 3 }] },
  } as ChartConfig);
  const fills = (re: RegExp) => nodes.flatMap((n) => (n.kind === "rect" && re.test(n.name ?? "") ? [n.fill] : []));
  expect(fills(/^quadrant-\d$/)).toHaveLength(4);
  expect(fills(/^quadrant-\d$/)).not.toContain(fills(/^band-0$/)[0]);
});
