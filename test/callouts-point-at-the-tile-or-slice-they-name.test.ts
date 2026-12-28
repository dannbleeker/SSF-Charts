import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import type { SceneNode } from "../src/core/scene";

/** Treemap and sunburst gave every category one placeholder place, so every callout pointed at the middle of the chart's top. */
const cfg = (kind: "treemap" | "sunburst", grouped: boolean, values: (number | null)[], category: number) =>
  ({
    kind,
    width: 640,
    height: 400,
    data: {
      categories: ["A", "B", "C", "D"].map((c, i) => (grouped ? `G${i % 2} | ${c}` : c)),
      series: [{ name: "S", values }],
    },
    decorations: { callouts: [{ text: "look", category }] },
  }) as ChartConfig;
const tailOf = (nodes: SceneNode[]) => {
  const tail = nodes.find((n) => n.name === "callout-tail-0");
  return tail?.kind === "line" ? tail : undefined;
};

it.each([
  ["treemap", false],
  ["treemap", true],
] as const)("a %s callout ends in the tile it names (grouped: %s)", (kind, grouped) => {
  for (let c = 0; c < 4; c++) {
    const { nodes } = buildChart(cfg(kind, grouped, [40, 30, 20, 10], c));
    const tile = nodes.find((n) => n.name === `tile-${c}`);
    const tail = tailOf(nodes);
    if (tile?.kind !== "rect" || !tail) throw new Error(`no tile or tail for ${c}`);
    expect(tail.x2).toBeGreaterThan(tile.x);
    expect(tail.x2).toBeLessThan(tile.x + tile.w);
    expect(tail.y2).toBeGreaterThan(tile.y);
    expect(tail.y2).toBeLessThan(tile.y + tile.h);
  }
});

it.each([false, true])("a sunburst callout ends in the slice it names (grouped: %s)", (grouped) => {
  for (let c = 0; c < 4; c++) {
    const { nodes } = buildChart(cfg("sunburst", grouped, [40, 30, 20, 10], c));
    const slice = nodes.find((n) => n.name === `slice-${c}`);
    const tail = tailOf(nodes);
    if (slice?.kind !== "wedge" || !tail) throw new Error(`no slice or tail for ${c}`);
    // The tail stops two points over its anchor.
    const [dx, dy] = [tail.x2 - slice.cx, tail.y2 + 2 - slice.cy];
    const r = Math.hypot(dx, dy);
    expect(r).toBeGreaterThan(slice.innerR ?? 0);
    expect(r).toBeLessThan(slice.r);
    const angle = ((Math.atan2(dx, -dy) * 180) / Math.PI + 360) % 360;
    expect((angle - slice.startAngle + 360) % 360).toBeLessThan(slice.endAngle - slice.startAngle);
  }
});

it.each(["treemap", "sunburst"] as const)("a %s callout on a category without a mark is not drawn", (kind) => {
  expect(tailOf(buildChart(cfg(kind, false, [40, null, 20, 10], 1)).nodes)).toBeUndefined();
  expect(tailOf(buildChart(cfg(kind, false, [40, 0, 20, 10], 0)).nodes)).toBeDefined();
});

/** The slices drawn were counted, not the categories, so a callout after a category that draws none pointed at its neighbour or nowhere. */
it.each([0, null, -5])("a sunburst callout ends in its slice when an earlier category is %s", (empty) => {
  const { nodes } = buildChart(cfg("sunburst", false, [empty, 30, 20, 10], 3));
  const slice = nodes.find((n) => n.name === "slice-3");
  const tail = tailOf(nodes);
  if (slice?.kind !== "wedge" || !tail) throw new Error("no slice or tail");
  const angle = ((Math.atan2(tail.x2 - slice.cx, slice.cy - tail.y2 - 2) * 180) / Math.PI + 360) % 360;
  expect(angle).toBeGreaterThan(slice.startAngle);
  expect(angle).toBeLessThan(slice.endAngle);
});
