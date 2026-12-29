import { describe, expect, it } from "vitest";
import { settledSum } from "../src/core/agg";
import { buildChart } from "../src/core/chart";
import type { ChartConfig, ChartKind } from "../src/core/types";
import { sheetToData } from "../src/taskpane/sheet-model";

/**
 * Money with decimals that comes to nothing leaves a residue of the arithmetic (1100.1 - 1000.3 - 99.8 is -4.3e-14). Printed, it
 * has twelve decimals, and a percentage of it runs to quadrillions. How large the numbers were is known only where they are added.
 */
const texts = (c: ChartConfig) => buildChart(c).nodes.flatMap((n) => (n.kind === "text" ? [n.text] : []));
const row = (formula: string) =>
  sheetToData({
    cells: [
      ["", "Jan"],
      ["Booked", "1100.1"],
      ["Paid", "1000.3"],
      ["Fee", "99.8"],
      ["Open", formula],
    ],
  }).series[3].values[0];

describe("a sum that cancels out is zero", () => {
  it.each(["=B2-B3-B4", "=SUM(1.1,2.2,-3.3)", "=AVG(1.1,2.2,-3.3)", "=(0.1+0.2)/0.3-1", "=1000000.1-1000000-0.1"])(
    "in the cell %s",
    (formula) => expect(row(formula)).toBe(0),
  );

  it("and a small number that was meant stays", () => {
    expect(row("=1000000+0.0001-1000000")).toBeCloseTo(0.0001, 8);
    expect(row("=0.000000001-0.000000002")).toBeCloseTo(-1e-9, 15);
    expect(settledSum([1e308, 1e308, -1e308, 5e307])).not.toBe(0);
  });

  it("in the total of a stack, the grand total and the bucket of the rest", () => {
    const values = [[1.1], [2.2], [-3.3]];
    const series = values.map((v, i) => ({ name: `S${i}`, values: v }));
    const base = { kind: "stacked" as ChartKind, width: 640, height: 360 };
    const all = [
      ...texts({ ...base, data: { categories: ["A"], series }, decorations: { totals: true, grandTotal: true } }),
      ...texts({
        ...base,
        data: { categories: ["A"], series: [{ name: "Big", values: [9] }, ...series] },
        otherBucket: { max: 2 },
      }),
    ];
    expect(all.filter((t) => /0\.0{4}|e-/.test(t))).toEqual([]);
  });
});
