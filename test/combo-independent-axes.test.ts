import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

const tallest = (line: number[], axes: "independent" | "shared") => {
  const sc = buildChart({
    kind: "combo",
    width: 640,
    height: 360,
    combo: { lineAxes: axes },
    data: {
      categories: ["A", "B", "C"],
      series: [
        { name: "S", values: [4, 5, 6] },
        { name: "L", values: line, type: "line" },
      ],
    },
  } as unknown as ChartConfig);
  const rects = sc.nodes.filter((n) => n.kind === "rect" && /seg|bar|col/.test(n.name ?? ""));
  return Math.max(...rects.map((n) => (n as { h: number }).h));
};

describe("combo with independent line axes", () => {
  it("scales the columns from the columns alone, whatever the lines reach", () => {
    const small = tallest([4, 5, 6], "independent");
    const big = tallest([4000, 5000, 6000], "independent");
    expect(big).toBeGreaterThan(small * 0.9);
  });
  it("a shared axis still stretches the columns to the line", () => {
    expect(tallest([4000, 5000, 6000], "shared")).toBeLessThan(tallest([4, 5, 6], "shared") * 0.1);
  });
});
