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

describe("a bump chart names a line only at the edges it reaches", () => {
  const names = (values: (number | null)[]) =>
    buildChart({
      kind: "line",
      width: 640,
      height: 360,
      data: {
        categories: ["Q1", "Q2", "Q3", "Q4"],
        series: [
          { name: "A", values: [1, 1, 1, 1] },
          { name: "B", values },
        ],
      },
      decorations: { bump: true },
    })
      .nodes.map((n) => n.name ?? "")
      .filter((n) => /^bump-label-.-1$/.test(n));

  it("not beside the last column when it stopped before it, where the name read as its rank there", () => {
    expect(names([2, 2, 2, 2])).toEqual(["bump-label-l-1", "bump-label-r-1"]);
    expect(names([2, 2, null, null])).toEqual(["bump-label-l-1"]);
    expect(names([null, 2, 2, 2])).toEqual(["bump-label-r-1"]);
    expect(names([null, 2, 2, null])).toEqual(["bump-label-r-1"]);
  });
});
