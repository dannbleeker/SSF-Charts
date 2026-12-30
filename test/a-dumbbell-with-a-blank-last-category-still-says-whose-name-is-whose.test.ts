import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";

const chips = (first: (number | null)[], second: (number | null)[]) =>
  buildChart({
    kind: "clustered",
    width: 480,
    height: 300,
    decorations: { barStyle: "range" },
    data: {
      categories: ["Q1", "Q2", "Q3", "Q4"],
      series: [
        { name: "2024", values: first },
        { name: "2025", values: second },
      ],
    },
  }).nodes.filter((n) => /^legend-chip-/.test(n.name ?? "")).length;

describe("a dumbbell chart", () => {
  it("chips its names where a series has no dot in the last category", () => {
    expect(chips([10, 20, 20, 30], [14, 28, 35, null])).toBe(2);
    expect(chips([10, 20, 20, null], [14, 28, 35, null])).toBe(2);
  });
  it("needs none where each name stands at its own dot", () => {
    expect(chips([10, 20, 20, 30], [14, 28, 35, 40])).toBe(0);
  });
});
