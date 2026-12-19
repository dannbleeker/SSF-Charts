import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

/**
 * A category sort moves the CAGR pair's ends to new positions. "p.a." is per
 * year, and the years between the authored categories do not change when the
 * columns are re-ranked: 10 -> 20 over 2019 -> 2022 is +26.0% p.a. whichever
 * way the bars are ordered. The period used to be read from the SORTED
 * positions, where the years no longer rise, so it fell back to a step count
 * of 1 and printed +100.0% p.a.
 */
const caption = (
  extra: Partial<ChartConfig>,
  categories = ["2019", "2020", "2021", "2022"],
  values = [10, 40, 30, 20],
) => {
  const scene = buildChart({
    kind: "stacked",
    width: 600,
    height: 400,
    data: { categories, series: [{ name: "S", values }] },
    decorations: { cagr: { from: 0, to: 3 }, totals: true },
    ...extra,
  } as ChartConfig);
  return scene.nodes.find((n) => n.name === "cagr-label") as { text: string } | undefined;
};

describe("the CAGR period survives a category sort", () => {
  it("prints the same rate unsorted and sorted either way", () => {
    const plain = caption({})?.text;
    expect(plain).toContain("26.0%");
    expect(caption({ categorySort: "descending" })?.text).toBe(plain);
    expect(caption({ categorySort: "ascending" })?.text).toBe(plain);
  });

  it("counts the authored steps between the two categories when they are not years", () => {
    // Q1 -> Q4 is three steps whatever order the sort leaves them in.
    const cats = ["Q1", "Q2", "Q3", "Q4"];
    const plain = caption({}, cats)?.text;
    expect(plain).toContain("26.0%");
    expect(caption({ categorySort: "descending" }, cats)?.text).toBe(plain);
  });

  it("keeps the period for a reverse-authored pair", () => {
    const plain = caption({ decorations: { cagr: { from: 3, to: 0 } } })?.text;
    expect(caption({ decorations: { cagr: { from: 3, to: 0 } }, categorySort: "descending" })?.text).toBe(plain);
  });

  it("holds for a pareto, which re-ranks the categories the same way", () => {
    const plain = caption({ kind: "clustered" })?.text;
    expect(caption({ kind: "clustered", pareto: true } as Partial<ChartConfig>)?.text).toBe(plain);
  });

  it("the difference arrow reads the same two data points after a sort", () => {
    const label = (extra: Partial<ChartConfig>) =>
      (
        buildChart({
          kind: "stacked",
          width: 600,
          height: 400,
          data: { categories: ["2019", "2020", "2021", "2022"], series: [{ name: "S", values: [10, 40, 30, 20] }] },
          decorations: { difference: { from: 0, to: 3 } },
          ...extra,
        } as ChartConfig).nodes.find((n) => n.name === "diff-label") as { text: string } | undefined
      )?.text;
    expect(label({})).toBeDefined();
    expect(label({ categorySort: "descending" })).toBe(label({}));
  });
});
