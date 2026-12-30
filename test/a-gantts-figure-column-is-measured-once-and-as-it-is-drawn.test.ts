import { expect, it, vi } from "vitest";

let measured = 0;
vi.mock("../src/core/scene", async (load) => {
  const real = await load<typeof import("../src/core/scene")>();
  return { ...real, textWidth: (...a: Parameters<typeof real.textWidth>) => (measured++, real.textWidth(...a)) };
});

// A setup file has loaded the engine already.
vi.resetModules();
const { buildChart } = await import("../src/core/chart");

const sections = (rows: number) =>
  buildChart({
    kind: "gantt",
    width: 900,
    height: 500,
    data: {
      categories: Array.from({ length: rows }, (_, i) => `Section ${i}`),
      series: [
        { name: "Start", values: Array(rows).fill(null) },
        { name: "Column C", values: Array.from({ length: rows }, (_, i) => i) },
      ],
    },
  });

it("measures a figure column once, not again for each section row", () => {
  measured = 0;
  sections(200);
  const small = measured;
  measured = 0;
  sections(400);
  expect(measured).toBeLessThan(small * 3);
});

it("sizes a figure column for the bold it draws its heading and section figures in", () => {
  const nodes = buildChart({
    kind: "gantt",
    width: 960,
    height: 300,
    data: {
      categories: ["Phase", ">Task"],
      series: [
        { name: "Start", values: [null, 1] },
        { name: "End", values: [null, 5] },
        { name: "Column Budget remaining", values: [100, 50] },
        { name: "Column Committed spend", values: [1234567890123, 5] },
      ],
    },
  }).nodes;
  const sizes = nodes.flatMap((n) => (n.kind === "text" && /^col-1-/.test(n.name ?? "") ? [n.fontSize] : []));
  expect(sizes.length).toBeGreaterThan(0);
  expect(new Set(sizes)).toEqual(new Set([10]));
});
