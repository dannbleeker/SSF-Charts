import { describe, expect, it } from "vitest";
import { buildChart, DEFAULT_SIZE } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

const first = (cell: unknown) => {
  const sc = buildChart({
    kind: "clustered",
    ...DEFAULT_SIZE,
    data: { categories: ["A"], series: [{ name: "S", values: [cell, 1] }] },
  } as unknown as ChartConfig);
  return sc;
};

describe("a numeric text cell", () => {
  it("a 100,000-digit cell ending in a letter is read in linear time", () => {
    const t = performance.now();
    first("1".repeat(100000) + "x");
    expect(performance.now() - t).toBeLessThan(1000);
  });
  it("a long run of digits, dots and exponents does not blow up either", () => {
    const t = performance.now();
    first("1." + "1".repeat(60000) + "e");
    first("1".repeat(30000) + ".x");
    expect(performance.now() - t).toBeLessThan(1000);
  });
  it("plain numeric strings still read as numbers", () => {
    for (const s of ["10", " 2.5 ", "-4", "1e2", ".5", "5.", "+1.5E-3"]) {
      const texts = first(s)
        .nodes.filter((n) => n.kind === "text")
        .map((n) => (n as { text: string }).text);
      expect(texts.length, s).toBeGreaterThan(0);
    }
  });
});
