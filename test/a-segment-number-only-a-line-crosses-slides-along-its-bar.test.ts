import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { overlaps, tightBox } from "../src/core/collide";
import { lineMeetsBox } from "../src/core/layout/line-labels";
import type { LineNode, RectNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/** A column's number that only the line ran through was never slid along its bar, so it stayed struck or cost the line its own number. */
const chart = (width: number, height: number, categories: number, series: number[][], extra: object = {}) =>
  ({
    kind: "combo",
    width,
    height,
    decorations: { segmentLabels: true },
    data: {
      categories: Array.from({ length: categories }, (_, i) => `c${i}`),
      series: series.map((values, i) => ({ name: `s${i}`, values })),
    },
    ...extra,
  }) as ChartConfig;

const withLines = (cfg: ChartConfig, lines: number) => {
  const all = cfg.data.series;
  all.forEach((s, i) => {
    if (i >= all.length - lines) s.type = "line";
  });
  return cfg;
};

const clustered = { combo: { columns: "clustered" } };
const cases: [string, ChartConfig][] = [
  [
    "sideways, two columns",
    withLines(
      chart(
        720,
        270,
        4,
        [
          [58, 42, 6, 26],
          [82, 18, 77, 66],
          [41, 32, 13, 60],
        ],
        { horizontal: true, ...clustered },
      ),
      1,
    ),
  ],
  [
    "sideways, five categories",
    withLines(
      chart(
        800,
        400,
        5,
        [
          [38, 48, 95, 73, 47],
          [22, 56, 59, 94, 33],
          [13, 47, 91, 80, 11],
        ],
        { horizontal: true, ...clustered },
      ),
      1,
    ),
  ],
  [
    "upright, stacked",
    withLines(
      chart(480, 300, 3, [
        [71, 11, 55],
        [89, 51, 47],
        [50, 6, 22],
      ]),
      1,
    ),
  ],
  [
    "sideways, below zero",
    withLines(
      chart(
        800,
        360,
        3,
        [
          [-7, -34, -78],
          [-24, -10, -80],
          [-76, -17, -15],
        ],
        {
          horizontal: true,
          segmentOrder: "reverse",
          combo: { columns: "clustered", overlap: 57 },
        },
      ),
      1,
    ),
  ],
  [
    "sideways, a minus sign under the line",
    withLines(
      chart(
        576,
        360,
        5,
        [
          [40, -20, 30, -35, 50],
          [30, -28, 22, 18, -25],
          [35, -24, 26, -10, 20],
        ],
        {
          horizontal: true,
          ...clustered,
        },
      ),
      1,
    ),
  ],
];

it.each(cases)("%s: every number is drawn and stands clear of the line", (_name, cfg) => {
  const nodes = buildChart(cfg).nodes;
  const segs = nodes.filter((n): n is TextNode => n.kind === "text" && /^label-\d+-\d+$/.test(n.name ?? ""));
  const numbers = nodes.filter((n): n is TextNode => n.kind === "text" && /^combo-label-/.test(n.name ?? ""));
  const marks = nodes.filter((n): n is RectNode => n.kind === "rect" && /^combo-marker-/.test(n.name ?? ""));
  const lines = nodes.filter((n): n is LineNode => n.kind === "line" && /^combo-line-/.test(n.name ?? ""));
  const count = cfg.data.categories.length;
  expect(numbers.map((n) => n.name)).toHaveLength(count);
  expect(segs).toHaveLength((cfg.data.series.length - 1) * count);
  for (const s of segs) {
    const b = tightBox(s);
    for (const m of marks) expect(overlaps(b, { x: m.x, y: m.y, w: m.w, h: m.h }), `${s.text} on a mark`).toBe(false);
    for (const l of lines) expect(lineMeetsBox(l, b), `${s.text} on ${l.name}`).toBe(false);
    for (const n of numbers) expect(overlaps(b, tightBox(n)), `${s.text} on ${n.text}`).toBe(false);
  }
});
