import { expect, it } from "vitest";
import { DEFAULT_STYLE } from "../src/core/style";
import { layoutBoxplot } from "../src/core/layout/boxplot";
import type { ChartConfig } from "../src/core/types";

/** The mean line, the arrows and a callout read one value a category. With groups it is the highest group's, as a clustered bar's. */
const rows = (group: string, medians: (number | null)[]) =>
  ["Min", "Q1", "Median", "Q3", "Max"].map((name, k) => ({
    name: `${name} | ${group}`,
    values: medians.map((m) => (m === null ? null : m + k - 2)),
  }));
const anchorsOf = (...groups: (number | null)[][]) =>
  layoutBoxplot(
    {
      kind: "boxplot",
      width: 480,
      height: 300,
      data: { categories: ["N", "S", "E"], series: groups.flatMap((g, i) => rows(String(2024 + i), g)) },
    } as ChartConfig,
    DEFAULT_STYLE,
    { totals: false, seriesLabels: true } as never,
  ).anchors;

it("takes the highest median of the groups, whichever group has it", () => {
  const a = anchorsOf([4, 9, 3], [15, 5, 12]);
  expect(a.columnValue).toEqual([15, 9, 12]);
  // Each stands on its own box: right of the category's middle for the second group, left for the first.
  expect(a.columnTopX![0]).toBeGreaterThan(a.categoryX[0]);
  expect(a.columnTopX![1]).toBeLessThan(a.categoryX[1]);
  expect(a.columnTop[0]).toBeLessThan(a.columnTop[1]);
});

it("counts a category whose first group is blank", () => {
  const a = anchorsOf([4, 7, null], [5, 8, 6]);
  expect(a.columnHasData).toEqual([true, true, true]);
  expect(a.columnValue[2]).toBe(6);
  expect(a.columnTop[2]).toBeLessThan(a.baselineY);
});

it("a category with no box in any group has no value", () => {
  const a = anchorsOf([4, 7, null], [5, 8, null]);
  expect(a.columnHasData).toEqual([true, true, false]);
  expect(a.columnTop[2]).toBe(a.baselineY);
});
