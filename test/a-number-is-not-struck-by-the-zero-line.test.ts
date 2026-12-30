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
    if (n.kind !== "text" || !/^(label|total)-/.test(n.name ?? "")) return [];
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
});
