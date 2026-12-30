import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";

const pie = (explode?: number[]) =>
  buildChart({
    kind: "pie",
    width: 360,
    height: 240,
    data: { categories: ["A", "B", "C"], series: [{ name: "S", values: [5, 0, 3] }] },
    ...(explode ? { pie: { explode } } : {}),
  });

it("an asked-for slice that has no value, or does not exist, leaves the pie as it was", () => {
  expect(pie([1]).nodes).toEqual(pie().nodes);
  expect(pie([7]).nodes).toEqual(pie().nodes);
});

it("a waffle with no categories draws its grid on the chart", () => {
  const scene = buildChart({ kind: "waffle", width: 160, height: 400, data: { categories: [], series: [] } });
  for (const n of scene.nodes) if (n.kind === "rect") expect(n.x + n.w).toBeLessThanOrEqual(160);
  expect(scene.nodes.some((n) => n.kind === "rect")).toBe(true);
});
