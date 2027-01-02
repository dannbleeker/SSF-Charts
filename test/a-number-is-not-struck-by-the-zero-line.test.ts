import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { tightBox } from "../src/core/collide";
import type { ChartConfig } from "../src/core/types";

/** The numbers the zero line runs through, and those off the top of the chart. */
function struck(cfg: ChartConfig): string[] {
  const nodes = buildChart(cfg).nodes;
  const base = nodes.find((n) => n.name === "baseline");
  if (base?.kind !== "line") throw new Error("no baseline");
  return nodes.flatMap((n) => {
    if (n.kind !== "text" || !/^(label|total|combo-label)-/.test(n.name ?? "")) return [];
    const b = tightBox(n);
    const hit = cfg.horizontal
      ? b.x < base.x1 - 0.5 && b.x + b.w > base.x1 + 0.5
      : b.y + 1 < base.y1 && b.y + b.h - 1 > base.y1;
    return hit || b.y < -1 ? [`${n.name}=${n.text}`] : [];
  });
}

const chart = (
  values: number[][],
  barStyle: "dot" | "lollipop" | "range",
  more: Partial<ChartConfig> = {},
): ChartConfig => ({
  kind: "clustered",
  width: 320,
  height: 200,
  data: {
    categories: values[0].map((_, i) => `C${i}`),
    series: values.map((v, i) => ({ name: `S${i}`, values: v })),
  },
  decorations: { barStyle, segmentLabels: true },
  ...more,
});

describe("dots, lollipops and ranges", () => {
  it("a number moved off another stays off the zero line", () => {
    const series = [
      [0, 2, 3, 2, 0, -1, 2],
      [0, 0, 0, 1, 3, 1, 3],
    ];
    expect(struck(chart(series, "lollipop"))).toEqual([]);
    expect(
      struck(
        chart(
          [
            [1, 0, 0],
            [2, 0, -1],
          ],
          "range",
          { width: 640, height: 300 },
        ),
      ),
    ).toEqual([]);
    expect(
      struck(
        chart(
          [
            [0, 0, -5, 2],
            [0, 6, 4, 8],
          ],
          "range",
        ),
      ),
    ).toEqual([]);
  });

  it.each(["dot", "lollipop", "range"] as const)("%s: a zero on a chart with nothing below zero", (barStyle) => {
    for (const series of [
      [
        [0, 5, 10, 3],
        [3, 0, 8, 0],
      ],
      [
        [1, 50, 20],
        [100, 60, 30],
      ],
    ])
      for (const size of [
        { width: 480, height: 300 },
        { width: 320, height: 200 },
        { width: 160, height: 120 },
      ])
        expect(struck(chart(series, barStyle, size))).toEqual([]);
  });

  it.each(["dot", "lollipop", "range"] as const)("%s: sideways too", (barStyle) => {
    const series =
      barStyle === "range"
        ? [
            [100, -3, -2],
            [90, -1, -1],
          ]
        : [[100, -3, -2]];
    expect(struck(chart(series, barStyle, { horizontal: true, width: 480, height: 250 }))).toEqual([]);
  });

  it("a zero at the top of the plot stays on the chart, with or without totals", () => {
    const cfg = chart([[0, -5, -8]], "dot");
    expect(struck(cfg)).toEqual([]);
    expect(struck({ ...cfg, decorations: { ...cfg.decorations, totals: true } })).toEqual([]);
    expect(buildChart(cfg).nodes.filter((n) => n.name === "label-0-0")).toHaveLength(1);
  });
});

describe("lines", () => {
  it("a point just under zero takes its number below it", () => {
    expect(
      struck({
        kind: "line",
        width: 480,
        height: 300,
        data: { categories: ["N", "S", "E"], series: [{ name: "Change", values: [40, -3, -2] }] },
        decorations: { segmentLabels: true },
      }),
    ).toEqual([]);
  });

  it("a number lifted past an error whisker clears the zero line", () => {
    for (const e of [0.3, 1, 2])
      for (const v of [-0.5, -1, -2])
        expect(
          struck({
            kind: "line",
            width: 480,
            height: 300,
            data: {
              categories: ["a", "b", "c"],
              series: [
                { name: "s", values: [10, v, v] },
                { name: "Error", values: [1, e, e] },
              ],
            },
            decorations: { segmentLabels: true },
          }),
        ).toEqual([]);
  });

  const lines = (series: number[][], more: Partial<ChartConfig> = {}): ChartConfig => ({
    kind: "line",
    width: 400,
    height: 260,
    data: {
      categories: series[0].map((_, i) => `C${i}`),
      series: series.map((values, i) => ({ name: `S${i}`, values })),
    },
    decorations: { segmentLabels: true },
    ...more,
  });
  const dip = [-20, -18, -15, -9, -1, -9, -15, -18, -20, -12, -1, -12];
  const close = [
    [30, 3, 28, 4],
    [-30, 2, -20, 3],
  ];

  it("the passes that move numbers apart keep off it", () => {
    expect(struck(lines(close))).toEqual([]);
    expect(struck(lines([dip], { width: 320, height: 220 }))).toEqual([]);
  });

  it("a combo's line numbers keep off it too", () => {
    const combo = (cols: number[], line: number[]) =>
      lines([cols, line], {
        kind: "combo",
        width: 480,
        height: 300,
        data: {
          categories: cols.map((_, i) => `C${i}`),
          series: [
            { name: "Sales", values: cols },
            { name: "Change", values: line, type: "line" },
          ],
        },
      });
    expect(struck(combo([40, 30, 50, 20], [10, -2, -3, -30]))).toEqual([]);
    expect(struck(combo([40, 30, 50, 20], [10, -1, -40, -30]))).toEqual([]);
  });

  it("a number with no room under its point stays off the category names", () => {
    const cfg = lines([[40, -1, 30, -1]], { width: 400, height: 200, scale: { min: -1, max: 50 } });
    const nodes = buildChart(cfg).nodes;
    const names = nodes.flatMap((n) => (n.kind === "text" && n.name?.startsWith("category-") ? [tightBox(n)] : []));
    expect(names.length).toBeGreaterThan(0);
    for (const n of nodes) {
      if (n.kind !== "text" || !n.name?.startsWith("label-")) continue;
      const b = tightBox(n);
      expect(names.filter((o) => b.y + b.h - 1 > o.y && b.x < o.x + o.w && o.x < b.x + b.w)).toEqual([]);
    }
  });

  it.each(["line", "area", "combo"] as const)("a sideways %s chart draws it, clear of the numbers", (kind) => {
    const cfg = lines(
      [
        [20, 1, -1, -20],
        [15, -2, 2, -10],
      ],
      { kind, horizontal: true, width: 480, height: 300 },
    );
    expect(buildChart(cfg).nodes.filter((n) => n.name === "baseline")).toHaveLength(1);
    expect(struck(cfg)).toEqual([]);
  });
});

describe("a waterfall number made smaller to stand in its bar", () => {
  const waterfall = (
    values: (number | null)[],
    total: number,
    width: number,
    height: number,
    more: Partial<ChartConfig> = {},
    categories = values.map((_, i) => `C${i}`),
  ): ChartConfig => ({
    kind: "waterfall",
    width,
    height,
    data: { categories, series: [{ name: "s", values }] },
    waterfall: { totalIndices: [total] },
    ...more,
  });

  it.each([
    waterfall([-26733570.3, -27786189.8, 100419210.2, -46920925.1, 51178702.6, null], 5, 150, 220, {
      horizontal: true,
    }),
    waterfall([0.3, -2.2, 4.4, 0.2, 4.9], 4, 240, 100, { style: { fontSize: 18 } }, [
      "Region 0",
      "A1",
      "Two\nlines2",
      "Q3",
      "A4",
    ]),
  ])("is not set across the zero line ($width x $height)", (cfg) => {
    expect(struck(cfg).filter((s) => s.startsWith("label-"))).toEqual([]);
  });
});
