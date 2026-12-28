import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

const drawn = (decorations: unknown, kind = "stacked") =>
  buildChart({
    kind,
    width: 480,
    height: 300,
    decorations,
    data: { categories: ["a", "b", "c", "d"], series: [{ name: "A", values: [1, 2, 3, 4] }] },
  } as unknown as ChartConfig)
    .nodes.filter((n) => /^(diff|cagr|callout|band)/.test(n.name ?? ""))
    .map((n) => n.name);

/** `Number(null)`, `Number("")` and `Number(true)` are numbers, so each of these claimed growth from a column nobody named. */
it("a decoration without a category to stand on is not drawn, whatever stands in the field", () => {
  for (const none of [undefined, null, "", " ", "a", true, [], {}, NaN, Infinity]) {
    const said = String(none);
    for (const kind of ["stacked", "clustered", "line"]) {
      expect(drawn({ difference: { from: none, to: 2 } }, kind), said).toEqual([]);
      expect(drawn({ difference: { from: 0, to: none } }, kind), said).toEqual([]);
      expect(drawn({ cagr: { from: none, to: 3 } }, kind), said).toEqual([]);
      expect(drawn({ cagr: { from: 0, to: none } }, kind), said).toEqual([]);
      expect(drawn({ callouts: [{ category: none, text: "x" }] }, kind), said).toEqual([]);
      expect(drawn({ bands: [{ axis: "category", from: none, to: 2 }] }, kind), said).toEqual([]);
    }
  }
});

it("a category written as text, past the end or between two is still read", () => {
  expect(drawn({ difference: { from: "0", to: 99 } })).toContain("diff-label");
  expect(drawn({ cagr: { from: "3", to: 0.4 } })).toContain("cagr-label");
  expect(drawn({ callouts: [{ category: "1", text: "x" }] })).toContain("callout-text-0");
});

it("a sorted or folded chart points at the same category and series however the number was written", () => {
  const texts = (from: unknown, to: unknown, series: unknown, extra: object) =>
    buildChart({
      kind: "clustered",
      width: 480,
      height: 300,
      ...extra,
      decorations: {
        difference: { from, to, series },
        cagr: { from, to, series },
        callouts: [{ category: to, series, text: "x" }],
      },
      data: {
        categories: ["2020", "2021", "2022", "2024"],
        series: [
          { name: "A", values: [9, 2, 3, 4] },
          { name: "B", values: [1, 1, 1, 1] },
          { name: "C", values: [1, 1, 2, 1] },
          { name: "D", values: [8, 12, 3, 7] },
        ],
      },
    } as unknown as ChartConfig).nodes.filter((n) => /^(diff|cagr|callout)/.test(n.name ?? ""));
  for (const extra of [
    {},
    { categorySort: "ascending" },
    { categorySort: "descending" },
    { otherBucket: { max: 2 } },
  ]) {
    const plain = texts(1, 3, 3, extra);
    expect(plain.length, JSON.stringify(extra)).toBeGreaterThan(5);
    expect(texts("1", "3", "3", extra), JSON.stringify(extra)).toEqual(plain);
    expect(texts(1.2, 99, 3, extra), JSON.stringify(extra)).toEqual(plain);
  }
});
