import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { overlaps } from "../src/core/collide";

it("boxes that only touch, a rounding error apart, do not overlap", () => {
  expect(overlaps({ x: 0, y: 0, w: 10, h: 10 }, { x: 0, y: 10 - 1e-12, w: 10, h: 10 })).toBe(false);
  expect(overlaps({ x: 0, y: 0, w: 10, h: 10 }, { x: 0, y: 9.99, w: 10, h: 10 })).toBe(true);
});

it.each([14, 15, 16, 17, 18])("keeps %i series names evenly spaced on a low stacked chart", (count) => {
  const names = buildChart({
    kind: "stacked",
    width: 480,
    height: 200,
    data: {
      categories: ["A", "B", "C"],
      series: Array.from({ length: count }, (_, i) => ({ name: `Series ${i + 1}`, values: [10, 12, 9] })),
    },
  })
    .nodes.flatMap((n) => (n.kind === "text" && n.name?.startsWith("series-label-") ? [n.y] : []))
    .sort((a, b) => a - b);
  const steps = names.slice(1).map((y, i) => y - names[i]);
  for (const step of steps) expect(step).toBeCloseTo(steps[0], 3);
});
