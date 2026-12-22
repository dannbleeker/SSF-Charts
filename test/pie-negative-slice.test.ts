import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";

const texts = (kind: string, values: number[]) =>
  (
    buildChart({
      kind,
      width: 480,
      height: 300,
      data: { categories: values.map((_, i) => `Cat${i + 1}`), series: [{ name: "S", values }] },
    } as any).nodes as any[]
  )
    .filter((n) => n.kind === "text")
    .map((n) => n.text as string);

// Documented in the manual, the skill reference and types.ts: a pie or doughnut draws only the
// positive part of a series, so a negative cell is not a slice and not in the hole's total.
describe("pie and doughnut with a negative cell", () => {
  it("draws no slice for it, and the labels are shares of the positive sum", () => {
    const t = texts("pie", [10, -5, 3]).join("|");
    expect(t).not.toContain("Cat2");
    expect(t).toContain("77%");
    expect(t).toContain("23%");
  });
  it("the doughnut hole totals the positive cells only", () => {
    const t = texts("doughnut", [10, -5, 3]);
    expect(t).toContain("13");
    expect(t).not.toContain("8");
  });
});
