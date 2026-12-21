import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { NodeBudgetExceeded, withNodeBudget } from "../src/core/node-budget";
import type { ChartConfig } from "../src/core/types";
import { MAX_PART_IDS } from "../src/render/chart-tags";
import { SceneTooLargeError, buildStoredScene } from "../src/render/scene-limit";
import { around, fits, grid, stopped, wellOver, type Make } from "./helpers/budget-sweep";

/**
 * SMALL MULTIPLES ARE BOUNDED AS A WHOLE, NOT ONE PANEL AT A TIME.
 *
 * `buildMultiples` builds each panel with `buildChart`, so the node budget saw one panel at a time and a 750 x 100
 * line multiples (100 panels) built 140,751 nodes before `assertDrawable` refused it. The panels before the one
 * being built now count against the bound, as the nodes they will leave once the canvas passes have run. Checked as
 * the property of the sibling test: the budget stops a multiples build only where the scene it returns does not fit.
 */
const CASES: [string, Make, number][] = [
  // The knob is the NUMBER OF PANELS (one per series), each of 750 categories.
  ["lines", (n) => ({ ...grid("line", 750, n, { segmentLabels: true }), multiples: {} }), 80],
  ["columns", (n) => ({ ...grid("clustered", 750, n), multiples: {} }), 80],
];

describe("small multiples are stopped by the node budget across their panels", () => {
  for (const [name, make, n0] of CASES)
    it(`${name}: stopped only where the scene it would have returned is past the bound`, () => {
      const seen = { fit: 0, over: 0 };
      const sizes = around(make, n0);
      for (const n of sizes) {
        const cfg = make(n);
        const fit = fits(cfg);
        if (fit) seen.fit++;
        else seen.over++;
        expect(stopped(cfg) && fit, `${name} at ${n} panels: stopped a scene assertDrawable admits`).toBe(false);
      }
      expect(seen.fit).toBeGreaterThan(0);
      expect(seen.over).toBeGreaterThan(0);
      // And a scene well past the bound in nodes is stopped, panel by panel, wherever the grid allows one.
      const far = wellOver(make, sizes[1]);
      if (far !== undefined && buildChart(make(far)).nodes.length > MAX_PART_IDS * 1.05)
        expect(stopped(make(far)), `${name} at ${far} panels: well past the bound and never stopped`).toBe(true);
    }, 300_000);

  it("750 x 100 line multiples are stopped before the last panel, and refused by the guarded build", () => {
    const cfg = { ...grid("line", 750, 100), multiples: {} } as ChartConfig;
    expect(stopped(cfg)).toBe(true);
    expect(() => buildStoredScene(cfg)).toThrow(SceneTooLargeError);
  }, 120_000);

  it("radar multiples (700 categories x 4 panels) stop within the stated overshoot of a small budget", () => {
    const BUDGET = 2000;
    const cfg = { ...grid("radar", 700, 4), multiples: { columns: 2 } } as ChartConfig;
    // Not stopped by a budget it fits under: the whole scene is 5,000 nodes or so, far past this one.
    expect(buildChart(structuredClone(cfg)).nodes.length).toBeGreaterThan(BUDGET + 1200);
    let count = -1;
    try {
      withNodeBudget(BUDGET, () => buildChart(structuredClone(cfg)));
    } catch (e) {
      if (!(e instanceof NodeBudgetExceeded)) throw e;
      count = e.count;
    }
    expect(count, "the budget never stopped the multiples build").toBeGreaterThan(BUDGET);
    expect(count).toBeLessThanOrEqual(BUDGET + 1200);
  }, 120_000);
});
