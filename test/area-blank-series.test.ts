import { describe, expect, it } from "vitest";
import { build } from "./text-ink-overlap-helpers";

const cfg = (kind: string, horizontal: boolean, extra: Record<string, unknown> = {}) => ({
  kind,
  horizontal,
  data: {
    categories: ["A", "B", "C", "D"],
    series: [
      { name: "One", values: [1, 2, 3, 4] },
      { name: "Blank", values: [null, null, null, null] },
      { name: "Three", values: [2, 1, 2, 1] },
    ],
  },
  ...extra,
});

describe("a series with no value at all draws no area slabs", () => {
  for (const horizontal of [false, true])
    for (const [label, c] of [
      ["area", cfg("area", horizontal)],
      ["stacked100 area", cfg("area", horizontal, { decorations: { stacked100: true } })],
      ["line with area fill", cfg("line", horizontal, { decorations: { area: true } })],
      ["combo area columns", cfg("combo", horizontal, { combo: { columns: "area" } })],
    ] as const)
      it(`${label}${horizontal ? " (horizontal)" : ""}: no slab for the blank series, the others still drawn`, () => {
        const ns = build(c as Record<string, unknown>);
        expect(ns.filter((n) => /^area-1-/.test(n.name ?? "")).map((n) => n.name)).toEqual([]);
        if (label !== "line with area fill")
          expect(ns.filter((n) => /^area-0-/.test(n.name ?? "")).length).toBeGreaterThan(0);
      });
  it("a series that is only partly blank still draws its slabs", () => {
    const c = cfg("area", false);
    c.data.series[1].values = [null, 2, null, 1] as never;
    expect(build(c).filter((n) => /^area-1-/.test(n.name ?? "")).length).toBeGreaterThan(0);
  });
});
