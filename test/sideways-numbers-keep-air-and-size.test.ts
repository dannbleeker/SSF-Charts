import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { tightBox } from "../src/core/collide";
import type { TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

const D = { seriesLabels: true, valueAxis: true, categoryAxis: true, segmentLabels: true };
const texts = (cfg: unknown, name: RegExp) =>
  buildChart(cfg as ChartConfig).nodes.filter(
    (n): n is TextNode => n.kind === "text" && !!n.text && name.test(n.name ?? ""),
  );
const combo = (bars: number[], lines: number[][]) => ({
  kind: "combo",
  horizontal: true,
  width: 520,
  height: 300,
  decorations: D,
  data: {
    categories: bars.map((_, i) => `Q${i + 1}`),
    series: [
      { name: "Revenue", values: bars },
      ...lines.map((values, i) => ({ name: `Plan ${"ABC"[i]}`, type: "line", values })),
    ],
  },
});

/** The narrowest gap between two numbers that share a row. */
function narrowest(labels: TextNode[]): number {
  let least = Infinity;
  const boxes = labels.map(tightBox);
  boxes.forEach((a, i) =>
    boxes.slice(i + 1).forEach((b) => {
      if (a.y < b.y + b.h && b.y < a.y + a.h) least = Math.min(least, Math.max(b.x - a.x - a.w, a.x - b.x - b.w));
    }),
  );
  return least;
}

describe("numbers beside sideways lines", () => {
  it("keeps air between two numbers of one row", () => {
    const line = {
      kind: "line",
      horizontal: true,
      width: 480,
      height: 400,
      decorations: D,
      data: {
        categories: ["C0", "C1"],
        series: [
          { name: "A", values: [30, 30] },
          { name: "B", values: [29, 28] },
        ],
      },
    };
    const labels = texts(line, /^label-/);
    expect(labels.length).toBe(3);
    expect(narrowest(labels)).toBeGreaterThan(1.4);
    const near = combo(
      [30, 30, 30, 30],
      [
        [30, 31, 32, 33],
        [31, 32, 33, 34],
      ],
    );
    expect(narrowest(texts(near, /^combo-label-/))).toBeGreaterThan(1.4);
  });

  it("prints a combo's numbers at one size where they can stand on either side of their points", () => {
    const labels = texts(
      combo(
        [-30, 45, -25, 40],
        [
          [-30, -31, 32, 33],
          [-31, -32, 33, 34],
        ],
      ),
      /^combo-label-/,
    );
    expect(labels.length).toBe(8);
    expect(new Set(labels.map((n) => n.fontSize)).size).toBe(1);
  });
});

describe("a quadrant's name", () => {
  const scatter = (y: number) => ({
    kind: "scatter",
    width: 480,
    height: 300,
    decorations: {
      valueAxis: true,
      categoryAxis: true,
      quadrants: { x: 50, y, labels: ["Stars", "Question marks", "Dogs", "Cash cows"] },
    },
    data: {
      categories: ["a", "b", "c", "d"],
      series: [
        { name: "X", values: [10, 40, 60, 90] },
        { name: "Y", values: [20, 55, 35, 95] },
      ],
    },
  });
  it("is left out of a quadrant too low to hold it", () => {
    const names = (y: number) => texts(scatter(y), /^quadrant-label-/).map((n) => n.text);
    expect(names(50)).toEqual(["Stars", "Question marks", "Dogs", "Cash cows"]);
    expect(names(2)).toEqual(["Stars", "Question marks"]);
  });
});

describe("a nudged label", () => {
  it("ignores a nudge larger than any chart", () => {
    const at = (dy: number) =>
      texts(
        {
          kind: "clustered",
          width: 480,
          height: 300,
          decorations: D,
          labelOffsets: { "label-0-0": { dx: 0, dy } },
          data: { categories: ["a"], series: [{ name: "S", values: [5] }] },
        },
        /^label-0-0$/,
      )[0].y;
    expect(at(1.7e308)).toBe(at(0));
    expect(at(5)).toBe(at(0) + 5);
  });
});
