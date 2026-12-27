import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";

const rowOrder = (rows: Record<string, (number | null)[]>) =>
  buildChart({
    kind: "heatmap",
    width: 480,
    height: 300,
    heatmap: { cluster: true },
    data: {
      categories: ["a", "b", "c", "d"],
      series: Object.entries(rows).map(([name, values]) => ({ name, values })),
    },
  })
    .nodes.flatMap((n) => (n.kind === "text" && Object.keys(rows).includes(n.text) ? [n] : []))
    .sort((a, b) => a.y - b.y)
    .map((n) => n.text)
    .join("");

describe("heatmap clustering of rows with blank cells", () => {
  // Read as zeros, the two blanks stood B nearer to the row of ones than to A, which it equals wherever both are known.
  it("compares two rows by the cells both have", () => {
    const order = rowOrder({ A: [10, 10, 10, 10], C: [1, 1, 1, 1], B: [10, 10, null, null] });
    expect(["ABC", "BAC", "CAB", "CBA"]).toContain(order);
  });
  it("leaves rows that are all alike in their order", () => {
    expect(rowOrder({ A: [1, 2, 3, 4], B: [1, 2, 3, 4], C: [1, 2, 3, 4] })).toBe("ABC");
  });
  it("still draws rows that share no cell, and a row that is blank", () => {
    expect(
      [...rowOrder({ A: [10, 10, null, null], B: [null, null, 9, 9], C: [null, null, null, null] })].sort(),
    ).toEqual(["A", "B", "C"]);
  });
});
