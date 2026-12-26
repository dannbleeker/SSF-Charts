import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { TextNode } from "../src/core/scene";
import { overlaps, tightBox } from "../src/core/collide";
import type { ChartConfig } from "../src/core/types";

const names = (ranks: number[][]) => {
  const { nodes } = buildChart({
    kind: "line",
    data: {
      categories: ["2021", "2022", "2023"],
      series: ranks.map((values, i) => ({ name: ["Alpha", "Beta", "Gamma", "Delta"][i], values })),
    },
    decorations: { bump: true },
    width: 480,
    height: 300,
  } as ChartConfig);
  return (side: "l" | "r") =>
    nodes.filter((n): n is TextNode => n.kind === "text" && !!n.name?.startsWith(`bump-label-${side}-`));
};

it("a bump chart names two lines that share a rank under each other, not on each other", () => {
  const at = names([
    [1, 2, 2],
    [1, 1, 2],
    [3, 3, 4],
    [4, 4, 4],
  ]);
  for (const side of ["l", "r"] as const) {
    const boxes = at(side).map(tightBox);
    expect(boxes).toHaveLength(4);
    boxes.forEach((a, i) => boxes.slice(i + 1).forEach((b) => expect(overlaps(a, b), side).toBe(false)));
  }
});

it("CONTROL: with no shared rank every name stands at its own line's end", () => {
  const ys = names([
    [1, 2, 2],
    [2, 1, 1],
    [3, 3, 4],
    [4, 4, 3],
  ])("r").map((n) => n.y);
  const pitch = ys[0] - ys[1];
  expect(ys[3] - ys[0]).toBeCloseTo(pitch, 6);
  expect(ys[2] - ys[3]).toBeCloseTo(pitch, 6);
});
