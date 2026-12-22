import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { overlappingPairs } from "./helpers/label-ink";

/**
 * A panel's mean-line label sat on its column total in every panel (46.5 pt2 at
 * 400x260, two series of [7, 7, 7], three columns). Panels share one value scale,
 * so columns that reach the scale maximum put their totals at the top of the plot,
 * where the panel's own title leaves a gap the mean label only just fits. The
 * label's climb moved 0.55 em at a time and stepped over that gap; it now also
 * tries the spots flush against what is settled.
 */
const mult = (w: number, h: number, columns: number, v: number, cats = 3) =>
  ({
    kind: "clustered",
    width: w,
    height: h,
    data: {
      categories: Array.from({ length: cats }, (_, i) => "C" + (i + 1)),
      series: [
        { name: "S1", values: Array(cats).fill(v) },
        { name: "S2", values: Array(cats).fill(v) },
      ],
    },
    decorations: { totals: true, valueLines: [{ mode: "mean" }] },
    multiples: { columns },
  }) as never;

const clash = (cfg: never) =>
  overlappingPairs(buildChart(cfg), (a, b) => /total-/.test(a + b) && /value-line-label/.test(a + b));

describe("a panel's total and its mean-line label", () => {
  it("the reported chart: 400x260, columns 3, all 7", () => {
    expect(clash(mult(400, 260, 3, 7))).toEqual([]);
  });

  it("hold clear across frames, values, columns and category counts (sweep)", () => {
    const bad: string[] = [];
    for (const [w, h] of [
      [400, 260],
      [360, 240],
      [480, 300],
      [440, 280],
      [520, 320],
    ])
      for (const columns of [1, 2, 3])
        for (const v of [7, 3, 12.5, 100])
          for (const cats of [2, 3, 4])
            for (const p of clash(mult(w, h, columns, v, cats))) bad.push(`${w}x${h} c${columns} v${v} n${cats}: ${p}`);
    expect(bad).toEqual([]);
  });
});
