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

/**
 * HOW FAR A STOPPED MULTIPLES BUILD GOES PAST THE BOUND, stated for what it is.
 *
 * A single chart stops within 1,200 nodes of the bound (one category of one loop). A small-multiples panel is
 * counted differently while it is built: its labels and rectangles are not counted (the composition's canvas passes
 * may still cut them, so they are not certain to stay), and are counted once the panel is placed. A build the bound
 * stops INSIDE a panel holds at most the bound plus 1,200 as before, and one the panel's end stops holds the nodes of
 * the panel that crossed it on top of the bound: up to a panel of 4,096 categories. Two panels of 700 categories
 * overshot a budget of 1,000 by 405, and the last panel of a build was never stopped at all (its scene came back,
 * to be refused by `assertDrawable`).
 */
describe("a stopped multiples build holds at most the bound plus the larger of 1,200 and one panel", () => {
  const BUDGET = 1000;
  const countAt = (cfg: ChartConfig): number => {
    try {
      withNodeBudget(BUDGET, () => buildChart(structuredClone(cfg)));
    } catch (e) {
      if (e instanceof NodeBudgetExceeded) return e.count;
      throw e;
    }
    return -1;
  };
  const onePanel = (cfg: ChartConfig): number =>
    buildChart({
      ...structuredClone(cfg),
      multiples: undefined,
      data: { ...cfg.data, series: [cfg.data.series[0]] },
    } as ChartConfig).nodes.length;

  for (const kind of ["clustered", "stacked", "line", "area"] as const)
    for (const C of [300, 700, 1500, 4000])
      it(`${kind}, 3 panels of ${C} categories`, () => {
        const cfg = { ...grid(kind, C, 3, { segmentLabels: true }), multiples: { columns: 2 } } as ChartConfig;
        const count = countAt(cfg);
        const panel = onePanel(cfg);
        // Panels that fit under the bound entirely are not stopped; the rest are, within the stated overshoot.
        if (panel * 3 <= BUDGET) expect(count).toBe(-1);
        else {
          expect(count, "never stopped").toBeGreaterThan(BUDGET);
          expect(count).toBeLessThanOrEqual(BUDGET + Math.max(1200, panel));
        }
      });

  it("the panel that takes a build past the bound stops it where it ends, last panel included", () => {
    // 2 panels of 703 nodes: the second ends at 1,406. Its own labels and rectangles were not counted while it was
    // built, and nothing came after it to count them, so the scene came back whole.
    const cfg = { ...grid("clustered", 700, 2), multiples: { columns: 2 } } as ChartConfig;
    expect(buildChart(structuredClone(cfg)).nodes.length).toBeGreaterThan(BUDGET);
    expect(countAt(cfg), "the last panel was not stopped").toBeGreaterThan(BUDGET);
    expect(countAt(cfg)).toBeLessThanOrEqual(BUDGET + onePanel(cfg));
  });

  it("does not stop a multiples scene that fits the bound", () => {
    const cfg = { ...grid("clustered", 700, 2), multiples: { columns: 2 } } as ChartConfig;
    expect(() =>
      withNodeBudget(buildChart(structuredClone(cfg)).nodes.length, () => buildChart(structuredClone(cfg))),
    ).not.toThrow();
  });
});
