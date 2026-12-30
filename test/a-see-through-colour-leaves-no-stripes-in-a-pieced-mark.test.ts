/** A slice is a fan of shapes in PowerPoint and an area a row of slabs: a see-through colour showed every overlap as a stripe. */
import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { alphaOf } from "../src/core/color";
import type { ChartKind } from "../src/core/types";

describe("a see-through colour on a mark drawn in pieces", () => {
  it.each<ChartKind>(["pie", "doughnut", "area"])("is mixed with the canvas (%s)", (kind) => {
    const { nodes } = buildChart({
      kind,
      width: 480,
      height: 300,
      style: { palette: ["#ff000080"] },
      data: { categories: ["A", "B"], series: [{ name: "S", values: [1, 2] }] },
    });
    const fills = nodes.flatMap((n) =>
      n.kind === "wedge" || (n.kind === "rect" && n.name?.startsWith("area-")) ? [n.fill!] : [],
    );
    expect(fills.length).toBeGreaterThan(0);
    expect(fills.filter((f) => alphaOf(f) < 1)).toEqual([]);
  });
});
