import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { tightBox } from "../src/core/collide";
import { cutOf } from "../src/core/layout/frame";
import type { TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/** A waterfall column's number slid along its bar to clear a line could come to stand in the cut of a broken axis. */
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
