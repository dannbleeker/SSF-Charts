import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { estimateOfficeShapes } from "../src/core/scene";
import { MAX_PART_IDS } from "../src/render/chart-tags";
import { assertDrawable, buildStoredScene } from "../src/render/scene-limit";
import { around, combo, fits, grid, stopped, wellOver, withErrorAndTarget, type Make } from "./helpers/budget-sweep";

/**
 * THE NODE BUDGET REFUSES A BUILD ONLY WHEN THE SCENE `assertDrawable` WOULD COUNT IS PAST THE BOUND.
 *
 * `scene-limit.ts` says "a build stopped at the bound is the refusal `assertDrawable` would have made of its
 * result", and it was not true: the layouts counted the nodes they had built, and `buildChart` takes some of them
 * out again at its end (a category name a narrow plot cut down to "", a label under the font floor, ...). A 3202 x 40
 * clustered chart returned 128,122 nodes, drawable, and the budget stopped it at 131,083; a 2151 x 20 line chart
 * with labels returned 129,073 and was stopped at 131,074. The same went for small multiples, whose panels the
 * budget saw one at a time (750 x 100 built 140,751 nodes before the render layer said no).
 *
 * This is the property, checked over every instrumented kind at sizes either side of the bound: for a config near
 * the bound, build it with no budget and look at the scene it returns, then build it under the budget. The budget
 * may stop it only if that scene does not fit.
 */
const CASES: [string, Make, number][] = [
  ["clustered, no labels", (n) => grid("clustered", n, 40, { segmentLabels: false, totals: false }), 2800],
  [
    "clustered, segment labels and totals",
    (n) => grid("clustered", n, 40, { segmentLabels: true, totals: true }),
    2800,
  ],
  ["stacked, segment labels and totals", (n) => grid("stacked", n, 40, { segmentLabels: true, totals: true }), 2800],
  ["stacked 100%", (n) => grid("stacked100", n, 40, { segmentLabels: true }), 2800],
  ["horizontal clustered", (n) => ({ ...grid("clustered", n, 40, { segmentLabels: true }), horizontal: true }), 2800],
  ["line, segment labels", (n) => grid("line", n, 20, { segmentLabels: true }), 2000],
  ["line, no labels", (n) => grid("line", n, 20, { segmentLabels: false, totals: false }), 2000],
  ["stacked area", (n) => grid("area", n, 20, { segmentLabels: true }), 2000],
  ["line, slope chart", (n) => grid("line", n, 20, { slope: true }), 3000],
  ["line, bump chart", (n) => grid("line", n, 20, { bump: true }), 3000],
  ["line, sparkline", (n) => grid("line", n, 40, { sparkline: true }), 3000],
  ["area, sparkline", (n) => grid("area", n, 24, { sparkline: true }), 3000],
  [
    "horizontal line, segment labels",
    (n) => ({ ...grid("line", n, 20, { segmentLabels: true }), horizontal: true }),
    2000,
  ],
  ["heat map", (n) => grid("heatmap", n, 40, { segmentLabels: true }), 1500],
  ["combo with overlay lines", combo, 1500],
  ["radar", (n) => grid("radar", n, 40, { segmentLabels: true }), 2000],
  ["waterfall", (n) => grid("waterfall", n, 128, { segmentLabels: true }), 3000],
  ["mekko", (n) => grid("mekko", n, 40, { segmentLabels: true }), 3000],
  [
    "clustered with Error and Target rows",
    (n) => withErrorAndTarget(grid("clustered", n, 40, { segmentLabels: false, totals: false })),
    2800,
  ],
  [
    "stacked with Error and Target rows, labels",
    (n) => withErrorAndTarget(grid("stacked", n, 40, { segmentLabels: true, totals: true })),
    2800,
  ],
  [
    "horizontal clustered with Error and Target rows",
    (n) => ({ ...withErrorAndTarget(grid("clustered", n, 40, { segmentLabels: false })), horizontal: true }),
    2800,
  ],
  ["line with Error and Target rows", (n) => withErrorAndTarget(grid("line", n, 20, { segmentLabels: true })), 2000],
  [
    "waterfall with Error and Target rows",
    (n) => withErrorAndTarget(grid("waterfall", n, 128, { segmentLabels: true })),
    3000,
  ],
];

describe("the node budget never stops a build whose scene fits", () => {
  for (const [name, make, n0] of CASES)
    it(`${name}: stopped only where the scene it would have returned is past the bound`, () => {
      const sizes = around(make, n0);
      const seen = { fit: 0, over: 0 };
      for (const n of sizes) {
        const cfg = make(n);
        const fit = fits(cfg);
        if (fit) seen.fit++;
        else seen.over++;
        const stop = stopped(cfg);
        expect(stop && fit, `${name} at ${n}: the budget stopped a scene assertDrawable admits`).toBe(false);
      }
      // Not vacuous: the sizes straddle the bound, so both answers are given.
      expect(seen.fit, `${name}: no size fit, the property was not exercised`).toBeGreaterThan(0);
      expect(seen.over, `${name}: no size was over, the stop was not exercised`).toBeGreaterThan(0);
      // And the other way: a scene well past the bound in NODES (the budget counts nodes; a radar's shapes pass the
      // bound sooner and are `assertDrawable`'s) is stopped, so every loop that builds it asks the budget.
      const far = wellOver(make, sizes[1]);
      if (far !== undefined && buildChart(make(far)).nodes.length > MAX_PART_IDS * 1.05)
        expect(stopped(make(far)), `${name} at ${far}: well past the bound and never stopped`).toBe(true);
    }, 300_000);

  it("the shape estimate agrees: a scene under the node bound is under the shape bound for these kinds", () => {
    const scene = buildChart(grid("clustered", 3202, 40, { segmentLabels: false, totals: false }));
    expect(scene.nodes.length).toBeLessThanOrEqual(MAX_PART_IDS);
    expect(estimateOfficeShapes(scene)).toBeLessThanOrEqual(MAX_PART_IDS);
  }, 120_000);
});

describe("the two stated cases", () => {
  it("clustered 3202 x 40 and line 2151 x 20 with labels are drawn, not refused for a count the scene never had", () => {
    for (const cfg of [
      grid("clustered", 3202, 40, { segmentLabels: false, totals: false }),
      grid("line", 2151, 20, { segmentLabels: true }),
    ])
      expect(() => assertDrawable(buildStoredScene(cfg))).not.toThrow();
  }, 120_000);
});
