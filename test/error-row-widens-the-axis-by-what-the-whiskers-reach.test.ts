import { describe, expect, it } from "vitest";
import { buildChart, valueExtent } from "../src/core/chart";
import { tightBox } from "../src/core/collide";
import type { ChartConfig } from "../src/core/types";

/**
 * An Error row widens the value axis by the whiskers: each stands on its OWN column, so the axis reaches the lowest
 * (value - minus) and the highest (value + plus). It subtracted the largest minus from the extent's 0, which opened an
 * empty band under the baseline of a chart with all-positive data. And a whisker is not drawn through the total or the
 * point label standing over it.
 */
const mk = (kind: string, values: number[][], err: number[], extra: Partial<ChartConfig> = {}): ChartConfig =>
  ({
    kind,
    width: 480,
    height: 300,
    title: "Revenue",
    data: {
      categories: ["Q1", "Q2", "Q3", "Q4"],
      series: [...values.map((v, i) => ({ name: "S" + i, values: v })), { name: "Error", values: err }],
    },
    ...extra,
  }) as ChartConfig;

describe("the axis an Error row asks for", () => {
  it("stays on the baseline for all-positive data (clustered, stacked, line, area, horizontal)", () => {
    for (const kind of ["clustered", "stacked", "line", "area"]) {
      for (const horizontal of [false, true]) {
        const e = valueExtent(mk(kind, [[100, 120, 140, 150]], [10, 12, 14, 15], { horizontal }));
        expect(e?.min, kind + horizontal).toBe(0);
      }
    }
  });
  it("reaches the lowest whisker end and the highest, on each kind's own anchor", () => {
    // clustered: tallest bar 150 + 15; stacked: the sum 100 + 15
    expect(
      valueExtent(
        mk(
          "clustered",
          [
            [100, 120, 140, 150],
            [20, 20, 20, 20],
          ],
          [10, 12, 14, 15],
        ),
      )?.max,
    ).toBe(165);
    expect(
      valueExtent(
        mk(
          "stacked",
          [
            [50, 60, 70, 75],
            [50, 60, 70, 75],
          ],
          [10, 12, 14, 15],
        ),
      )?.max,
    ).toBe(165);
    // line: the first series' value, and each whisker on its own point (70 + 14, not 75 + 14)
    expect(valueExtent(mk("line", [[50, 60, 70, 75]], [10, 12, 14, 1]))?.max).toBe(84);
  });
  it("goes below zero only as far as a whisker does, on negative data", () => {
    const e = valueExtent(mk("clustered", [[-50, -60, -40, -70]], [6, 8, 9, 10]));
    expect(e).toEqual({ min: -80, max: 0 });
    // mixed: a column of 5 with a minus of 30 reaches -25
    expect(valueExtent(mk("clustered", [[5, 60, 40, 70]], [0, 0, 0, 0]))?.min).toBe(0);
    expect(
      valueExtent(
        mk("clustered", [[5, 60, 40, 70]], [0, 0, 0, 0], {
          data: {
            categories: ["Q1", "Q2", "Q3", "Q4"],
            series: [
              { name: "S0", values: [5, 60, 40, 70] },
              { name: "Error-", values: [30, 1, 1, 1] },
            ],
          },
        }),
      )?.min,
    ).toBe(-25);
  });
});

describe("a label over an error whisker", () => {
  const stem = (c: ChartConfig, i: number) => {
    const n = buildChart(c).nodes.find((m) => m.name === `error-${i}`);
    if (n?.kind !== "line") throw new Error("no stem");
    return n;
  };
  const hits = (c: ChartConfig, name: string, i: number) => {
    const s = buildChart(c).nodes;
    const t = s.find((m) => m.name === name);
    const l = s.find((m) => m.name === `error-${i}`);
    if (t?.kind !== "text" || l?.kind !== "line") throw new Error("missing " + name);
    const b = tightBox(t);
    const x = l.x1;
    return b.x < x && b.x + b.w > x && b.y < Math.max(l.y1, l.y2) && b.y + b.h > Math.min(l.y1, l.y2);
  };
  const two = [
    [50, 60, 70, 75],
    [20, 25, 30, 34],
  ];
  it.each([0, 1, 2, 3])("a stacked total stands above its whisker's cap (category %i)", (i) => {
    const c = mk("stacked", two, [6, 8, 9, 10], { decorations: { totals: true } });
    expect(hits(c, `total-${i}`, i)).toBe(false);
    const t = buildChart(c).nodes.find((m) => m.name === `total-${i}`);
    expect(t?.kind === "text" && tightBox(t).y + tightBox(t).h).toBeLessThanOrEqual(
      Math.min(stem(c, i).y1, stem(c, i).y2),
    );
  });
  it.each([0, 1, 2, 3])("a line's point label stands clear of its whisker (category %i)", (i) => {
    expect(hits(mk("line", two, [6, 8, 9, 10]), `label-0-${i}`, i)).toBe(false);
  });
  it.each([0, 1, 2, 3])("a clustered total stands clear of its whisker (category %i)", (i) => {
    expect(hits(mk("clustered", two, [6, 8, 9, 10], { decorations: { totals: true } }), `total-${i}`, i)).toBe(false);
  });
  it.each([0, 1, 2, 3])("a sideways total stands past its whisker's cap (category %i)", (i) => {
    const c = mk("stacked", two, [6, 8, 9, 10], { horizontal: true, decorations: { totals: true } });
    expect(hits(c, `total-${i}`, i)).toBe(false);
  });
  it("beside the whisker, not above, where above would meet the title", () => {
    const c = mk("stacked", two, [6, 8, 9, 10], { height: 120, decorations: { totals: true } });
    const nodes = buildChart(c).nodes;
    for (let i = 0; i < 4; i++) {
      const t = nodes.find((m) => m.name === `total-${i}`);
      if (t?.kind === "text") expect(tightBox(t).y).toBeGreaterThanOrEqual(0);
      expect(hits(c, `total-${i}`, i)).toBe(false);
    }
  });
});

it("a blank category has no whisker and does not widen the axis", () => {
  for (const kind of ["line", "clustered", "stacked", "area"]) {
    const cfg = mk(kind, [[10, 12, null as unknown as number, 18]], [1, 1, 1, 2]);
    const names = buildChart(cfg).nodes.map((n) => n.name);
    expect(names, kind).not.toContain("error-2");
    expect(names, kind).toContain("error-1");
    expect(valueExtent(cfg)?.min, kind).toBe(0);
  }
});
