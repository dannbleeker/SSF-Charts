/**
 * A chart is drawn once more with the room its growth arrow lacks, and the sparkline, which lays out its own plot, did not read that
 * room: the arrow ran through the line it was to pass over.
 */
import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

const shapes = [
  [40, 90, 95, 60, 55],
  [90, 95, 96, 30, 20],
  [40, 45, 50, 60, 80],
];
const sizes = [
  [160, 50],
  [320, 80],
  [320, 120],
  [480, 160],
  [480, 300],
];
/** How far the deepest point of the data between the arrow's ends reaches over the arrow; undefined where none is drawn. */
function over(cfg: ChartConfig): number | undefined {
  const { nodes } = buildChart(cfg);
  const arrow = nodes.find((n) => n.name === "cagr-line");
  if (arrow?.kind !== "line") return undefined;
  const at = (x: number) => arrow.y1 + ((x - arrow.x1) / (arrow.x2 - arrow.x1)) * (arrow.y2 - arrow.y1);
  const reach = nodes.flatMap((n) =>
    n.kind === "line" && /^spark-\d/.test(n.name ?? "") ? [at(n.x1) - n.y1, at(n.x2) - n.y2] : [],
  );
  return Math.max(...reach);
}

for (const kind of ["line", "area"] as const)
  it(`${kind}: the arrow passes over the line, or is left out`, () => {
    let drawn = 0;
    for (const values of shapes)
      for (const [width, height] of sizes) {
        const data = { categories: ["Q1", "Q2", "Q3", "Q4", "Q5"], series: [{ name: "Rev", values }] };
        const decorations = { sparkline: true, cagr: { from: 0, to: 4 } };
        const depth = over({ kind, width, height, data, decorations });
        if (depth === undefined) continue;
        drawn++;
        expect(depth, `${values} at ${width}x${height}`).toBeLessThanOrEqual(0);
      }
    expect(drawn).toBeGreaterThan(5);
  });
