import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { Decorations } from "../src/core/types";

const nodes = (decorations: Partial<Decorations>) =>
  buildChart({
    kind: "clustered",
    width: 520,
    height: 340,
    multiples: { columns: 2 },
    data: {
      categories: ["Q1", "Q2", "Q3", "Q4"],
      series: [
        { name: "Target", values: [8, 8, 8, 8] },
        { name: "North", values: [4, 7, 9, 12] },
        { name: "South", values: [14, 12, 10, 9] },
        { name: "East", values: [3, 5, 6, 8] },
      ],
    },
    decorations,
  }).nodes;
/** The panels that hold a node of this name. */
const panels = (decorations: Partial<Decorations>, name: RegExp) => [
  ...new Set(nodes(decorations).flatMap((n) => (name.test(n.name ?? "") ? [n.name!.split("-")[0]] : []))),
];

describe("small multiples and a decoration that names one series", () => {
  // Counted as the sheet's rows are, the Target row above included: 3 is East, the third panel.
  it("draws it on that series' panel only", () => {
    expect(panels({ callouts: [{ text: "Peak", category: 3, series: 3 }] }, /callout/)).toEqual(["p2"]);
    expect(panels({ cagr: { from: 0, to: 3, series: 3 } }, /cagr/)).toEqual(["p2"]);
    expect(panels({ difference: { from: 0, to: 3, series: 3 } }, /diff/)).toEqual(["p2"]);
  });
  it("draws one that names none on every panel", () => {
    expect(panels({ callouts: [{ text: "Launch", category: 1 }] }, /callout/)).toEqual(["p0", "p1", "p2"]);
    expect(panels({ cagr: { from: 0, to: 3 } }, /cagr/)).toEqual(["p0", "p1", "p2"]);
  });
  it("leaves the panels' plots equally high, so that equal values are equally long", () => {
    for (const d of [{ cagr: { from: 0, to: 3, series: 3 } }, { difference: { from: 0, to: 3, series: 3 } }]) {
      const bar = (name: string) => nodes(d).find((n) => n.name === name) as { h: number };
      // South's Q2 and North's Q4 are both 12, East's Q4 is 8 as is no other; East holds the arrow.
      expect(bar("p1-seg-0-1").h).toBeCloseTo(bar("p0-seg-0-3").h, 6);
      expect(bar("p2-seg-0-3").h / 8).toBeCloseTo(bar("p0-seg-0-3").h / 12, 1);
    }
  });
  it("keeps no empty variance strip", () => {
    expect(panels({ variance: { actual: 1, reference: 2 } }, /variance/)).toEqual([]);
  });
});
