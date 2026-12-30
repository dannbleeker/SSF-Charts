import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { overlaps, tightBox } from "../src/core/collide";
import type { TextNode } from "../src/core/scene";

describe("the totals of a clustered-stacked chart", () => {
  it.each([1_250_000, 12_500, 1500])("never print through each other (%i)", (v) => {
    const categories = Array.from({ length: 12 }, (_, i) => "M" + i);
    const totals = buildChart({
      kind: "stacked",
      width: 480,
      height: 300,
      decorations: { totals: true },
      data: {
        categories,
        series: [
          { name: "Budget", stack: 0, values: categories.map(() => v) },
          { name: "Actual", stack: 1, values: categories.map(() => v + 12) },
        ],
      },
    }).nodes.filter((n): n is TextNode => n.kind === "text" && /^total-/.test(n.name ?? ""));
    const boxes = totals.map(tightBox);
    for (let i = 0; i < boxes.length; i++)
      for (let j = i + 1; j < boxes.length; j++) expect(overlaps(boxes[i], boxes[j])).toBe(false);
    // Each stack's are all drawn or all left out, never one missing among its neighbours.
    for (const stack of ["-s0", "-s1"]) expect([0, 12]).toContain(totals.filter((t) => t.name!.endsWith(stack)).length);
  });
});
