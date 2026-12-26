import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";

const links = (bridgeGaps?: boolean) =>
  buildChart({
    kind: "line",
    width: 640,
    height: 360,
    data: {
      categories: ["Q1", "Q2", "Q3"],
      series: [
        { name: "A", values: [1, null, 2] },
        { name: "B", values: [2, 1, 1] },
      ],
    },
    decorations: { bump: true, bridgeGaps },
  }).nodes.filter((n) => n.kind === "line" && /^bump-/.test(n.name ?? "")).length;

describe("a bump chart follows Bridge gaps, as the line chart does", () => {
  it("joins across an empty cell only when asked", () => {
    expect(links()).toBe(2);
    expect(links(true)).toBe(3);
  });
});
