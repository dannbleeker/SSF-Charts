import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { tightBox } from "../src/core/collide";
import { cutOf } from "../src/core/layout/frame";
import type { TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/** A waterfall column's number at the height of a broken axis's cut could end up in it: a slide along its bar leaves it there. */
const chart = (width: number, height: number, from: number, to: number, series: (number | null)[][], size?: number) =>
  ({
    kind: "combo",
    width,
    height,
    combo: { columns: "waterfall" },
    axisBreak: { from, to },
    ...(size ? { style: { fontSize: size } } : {}),
    decorations: { segmentLabels: true },
    data: {
      categories: Array.from({ length: series[0].length }, (_, i) => `c${i}`),
      series: series.map((values, i) => ({ name: `s${i}`, values, ...(i ? { type: "line" } : {}) })),
    },
  }) as ChartConfig;

it.each([
  [
    "a number under the break",
    chart(720, 300, 20, 70, [
      [21, 3, null, null],
      [140, 48, 142, 88],
    ]),
  ],
  [
    "a number under its bar",
    chart(
      800,
      360,
      20,
      80,
      [
        [17, 23, 19],
        [10, null, 130],
        [136, 42, 72],
      ],
      18,
    ),
  ],
  [
    "a number at the cut that goes under its bar",
    chart(720, 360, 7, 39, [
      [18, 19, 39, 97, 150],
      [29, 124, -15, 146, 103],
    ]),
  ],
  [
    "a number that stays above the cut",
    chart(800, 200, 9, 56, [
      [12, 72, 34, 110, 22],
      [23, 9, 30, 44, 134],
      [28, 112, 123, 19, 33],
    ]),
  ],
  [
    "a number that goes under its bar, just past the cut",
    chart(779, 325, 60, 101, [
      [67, -1, 126, 108, 33],
      [-17, 103, 24, 28, 76],
    ]),
  ],
  [
    "a number whose bar the break swallows",
    chart(480, 540, 160, 840, [
      [450, 210, null],
      [1030, 830, 1460],
      [1230, 60, 1500],
    ]),
  ],
])("%s", (_name, cfg) => {
  const nodes = buildChart(cfg).nodes;
  const cut = cutOf(nodes)!;
  expect(cut).toBeTruthy();
  const numbers = nodes.filter((n): n is TextNode => n.kind === "text" && /^label-\d+(-s\d+)?$/.test(n.name ?? ""));
  expect(numbers.length).toBeGreaterThan(1);
  for (const n of numbers) {
    const b = tightBox(n);
    expect(b.y + b.h * 0.8 > cut.from && b.y + b.h * 0.2 < cut.to, `${n.text} in the cut`).toBe(false);
  }
});

it("leaves the line its number where the column's starts at the cut", () => {
  const nodes = buildChart(
    chart(
      720,
      300,
      57,
      115,
      [
        [75, 30],
        [34, 111],
      ],
      8,
    ),
  ).nodes;
  const names = nodes.map((n) => n.name);
  expect(names).toContain("combo-label-0-1");
  expect(names).toContain("label-1");
});
