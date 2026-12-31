import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { textWidth } from "../src/core/scene";
import type { TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

const texts = (cfg: object) => buildChart(cfg as ChartConfig).nodes.filter((n): n is TextNode => n.kind === "text");

it("keeps a line's number on the canvas at a mekko row thinner than it", () => {
  const nodes = texts({
    kind: "combo",
    width: 434,
    height: 340,
    horizontal: true,
    secondaryAxis: true,
    combo: { columns: "mekko", lineAxes: "independent" },
    style: { fontSize: 14 },
    data: {
      categories: ["c0", "c1"],
      series: [
        { name: "s0", values: [246, -361] },
        { name: "s1", values: [361, -308] },
        { name: "s2", type: "line", values: [494, 31] },
      ],
    },
  });
  const numbers = nodes.filter((n) => n.name?.startsWith("combo-label-"));
  expect(numbers.length).toBe(2);
  for (const n of numbers) expect(n.y + n.h).toBeLessThanOrEqual(340);
});

it("measures a sideways waterfall's total as bold as it draws it", () => {
  for (let big = 1500; big < 60000; big += 100) {
    const nodes = buildChart({
      kind: "waterfall",
      width: 480,
      height: 300,
      horizontal: true,
      style: { fontSize: 18 },
      numberFormat: { suffix: " million DKK", decimals: 0 },
      data: { categories: ["a", "b", "t"], series: [{ name: "x", values: [100000, big - 100000, null] }] },
      waterfall: { totalIndices: [2] },
    } as ChartConfig).nodes;
    const bar = nodes.find((n) => n.name === "bar-2" && n.kind === "rect");
    const total = nodes.find((n): n is TextNode => n.name === "label-2" && n.kind === "text");
    // A number inside its bar is written in the bar's own box.
    if (bar?.kind === "rect" && total && total.color?.toUpperCase() === "#FFFFFF")
      expect(textWidth(total.text, total.fontSize, true), `${big}`).toBeLessThanOrEqual(bar.w);
  }
});

it("keeps numbers on the canvas where the lines' numbers have to move off one another", () => {
  for (const [width, height, fontSize, s0, l0, l1] of [
    [480, 270, 12, [96, 172, 365, 2], [50, 18, 76, 75], [37, 36, 23, 80]],
    [160, 200, 14, [-39, 96, -115, 129, 13, -31], [12, -138, 39, 27, 12, -149], null],
  ] as const) {
    const nodes = texts({
      kind: "combo",
      width,
      height,
      horizontal: true,
      secondaryAxis: l1 === null,
      combo: { columns: "mekko", ...(l1 === null ? { lineAxes: "independent" } : {}) },
      style: { fontSize },
      decorations: { segmentLabels: true, seriesLabels: true },
      data: {
        categories: s0.map((_, i) => `c${i}`),
        series: [
          { name: "s0", values: [...s0] },
          ...(l1 ? [{ name: "s1", values: [166, 109, 377, 2] }] : []),
          { name: "Margin0", type: "line", values: [...l0] },
          ...(l1 ? [{ name: "Margin1", type: "line", values: [...l1] }] : []),
        ],
      },
    });
    for (const n of nodes.filter((t) => t.name?.startsWith("combo-label-"))) {
      expect(n.y, `${width} ${n.text}`).toBeGreaterThanOrEqual(0);
      expect(n.y + n.h, `${width} ${n.text}`).toBeLessThanOrEqual(height);
    }
  }
});
