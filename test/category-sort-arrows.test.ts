import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { TextNode } from "../src/core/scene";

// A category sort moves WHERE a CAGR or difference arrow stands, never what it
// says: "2022 -> 2025" is +60% whichever way the columns are ordered. The moved
// ends used to be re-sorted, so a sort that reversed the two printed the inverse.
const cfg = (sort: "ascending" | "descending" | undefined, extra: object, kind = "clustered") =>
  ({
    kind,
    width: 480,
    height: 300,
    ...(sort ? { categorySort: sort } : {}),
    data: { categories: ["2022", "2023", "2024", "2025"], series: [{ name: "Rev", values: [100, 110, 125, 160] }] },
    decorations: { totals: true, ...extra },
  }) as never;
const label = (c: never, name: string) =>
  (buildChart(c).nodes.find((n) => n.name === name) as TextNode | undefined)?.text;

describe("categorySort keeps the direction of an arrow", () => {
  it("difference 2022 -> 2025 is +60% sorted either way", () => {
    for (const sort of [undefined, "ascending", "descending"] as const)
      expect(label(cfg(sort, { difference: { from: 0, to: 3 } }), "diff-label"), String(sort)).toBe("+60%");
  });
  it("a reversed difference pair keeps its (negative) reading under a sort", () => {
    expect(label(cfg("descending", { difference: { from: 3, to: 0 } }), "diff-label")).toBe("-38%");
  });
  it("cagr 2022 -> 2025 is +17.0% p.a. sorted either way", () => {
    for (const sort of [undefined, "ascending", "descending"] as const)
      expect(label(cfg(sort, { cagr: { from: 0, to: 3 } }), "cagr-label"), String(sort)).toBe("+17.0% p.a.");
  });
  it("a cagr pair written backwards still reads forward, sorted or not", () => {
    for (const sort of [undefined, "descending"] as const)
      expect(label(cfg(sort, { cagr: { from: 3, to: 0 } }), "cagr-label"), String(sort)).toBe("+17.0% p.a.");
  });
  it("the pareto reuses it: arrows keep their direction after the ranking", () => {
    const s = buildChart({
      kind: "clustered",
      width: 480,
      height: 300,
      pareto: true,
      data: { categories: ["a", "b", "c", "d"], series: [{ name: "S", values: [10, 40, 20, 80] }] },
      decorations: { difference: { from: 0, to: 3 } },
    } as never);
    // a (10) -> d (80) is +700% however the ranking orders them
    expect((s.nodes.find((n) => n.name === "diff-label") as TextNode | undefined)?.text).toBe("+700%");
  });
});
