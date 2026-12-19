import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

/**
 * A breakout moves some slices into a stacked bar beside the pie. The main
 * slices keep the colour of their own category, so a bar segment that took the
 * NEXT free palette slot (`mainsCount + j`) landed on the colour of a main slice
 * it has nothing to do with: with five categories and the first two broken out,
 * "A" wore the colour of "D" and "B" the colour of "E", and the chart read as one
 * category in two places.
 */
const mk = (breakout?: number[], extra: Record<string, unknown> = {}) =>
  buildChart({
    kind: "pie",
    width: 480,
    height: 300,
    data: {
      categories: ["A", "B", "C", "D", "E"],
      series: [{ name: "S", values: [10, 12, 30, 25, 23], ...extra }],
    },
    pie: breakout ? { breakout } : undefined,
  } as ChartConfig);
const fills = (s: ReturnType<typeof mk>, re: RegExp) =>
  s.nodes.filter((n) => re.test(n.name ?? "")).map((n) => (n as { fill?: string }).fill);

describe("pie breakout colours", () => {
  it("no bar segment shares a fill with a main slice", () => {
    const s = mk([0, 1]);
    const main = fills(s, /^slice-\d+$/);
    const bar = fills(s, /^breakout-seg-/);
    expect(bar).toHaveLength(2);
    for (const f of bar) expect(main).not.toContain(f);
  });

  it("a broken-out category keeps the colour it has in the plain pie", () => {
    const plain = fills(mk(), /^slice-\d+$/);
    const s = mk([0, 1]);
    expect(fills(s, /^breakout-seg-/)).toEqual([plain[0], plain[1]]);
    const main = fills(s, /^slice-\d+$/);
    // the surviving slices are not recoloured either
    for (const c of [2, 3, 4]) expect(fills(s, new RegExp(`^slice-${c}$`))[0]).toBe(plain[c]);
    expect(main.length).toBeGreaterThan(0);
  });

  it("a per-cell colour on a broken-out category still wins", () => {
    const s = mk([0, 1], { colors: ["#112233", null, null, null, null] });
    expect(fills(s, /^breakout-seg-/)[0]).toBe("#112233");
  });
});
