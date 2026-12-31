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
