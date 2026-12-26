import { describe, expect, it, vi } from "vitest";

const peak = vi.hoisted(() => ({ held: 0 }));
vi.mock("../src/core/node-budget", async (orig) => {
  const m = (await orig()) as typeof import("../src/core/node-budget");
  return {
    ...m,
    checkNodeBudget: (count: number, nodes?: readonly import("../src/core/scene").SceneNode[]) => {
      if (count > peak.held) peak.held = count;
      return m.checkNodeBudget(count, nodes);
    },
  };
});

import type { RectNode, SceneNode } from "../src/core/scene";
import type { Make } from "./helpers/budget-sweep";

// The setup file has already loaded the engine, so the modules are loaded again under the wrapper above.
vi.resetModules();
const { buildChart } = await import("../src/core/chart");
const { NodeBudgetExceeded, checkNodeBudget, withEndPass, withNodeBudget } = await import("../src/core/node-budget");
const { MAX_PART_IDS } = await import("../src/render/chart-tags");
const { around, fits, grid, stopped } = await import("./helpers/budget-sweep");

/**
 * THE NODE BUDGET HAS A CEILING ON WHAT A BUILD HOLDS, WHATEVER THE LEDGER SAYS THE END MAY REMOVE.
 *
 * The ledger (`node-budget.ts`) takes off every node the end of `buildChart` may remove, and a node with a
 * non-finite coordinate is one of them, so a grid of +-1e300 values has every mark "removable" and the check
 * never stops it: a 4096 x 16 line chart held 200,691 nodes (1.53 times the bound) and the passes after it ran
 * for minutes. A build holding more than `RAW_CEILING_FACTOR` times the bound is stopped without asking.
 *
 * The factor is not 2: a line chart at width 1 with every label on holds 2.3 times what it returns, and the
 * returned scene fits.
 */
/** The ceiling, in times the bound. Written out here so the test fails when it is moved, either way. */
const RAW_CEILING_FACTOR = 4;

const nan = (i: number): RectNode => ({ kind: "rect", x: NaN, y: i, w: 1, h: 1, fill: "#000" }) as RectNode;

describe("a build holding more than the ceiling is stopped, though all of it may be removed", () => {
  const BOUND = 100;
  const ctx = { width: 480, baseFontSize: 12, priority: "columns" as const, moved: new Set<string>() };
  const hold = (n: number) => {
    const nodes: SceneNode[] = Array.from({ length: n }, (_, i) => nan(i));
    withNodeBudget(BOUND, () =>
      withEndPass(
        () => ctx,
        () => checkNodeBudget(n, nodes),
      ),
    );
  };

  it("lets a build whose nodes are all removable hold up to the ceiling", () => {
    expect(() => hold(BOUND * RAW_CEILING_FACTOR)).not.toThrow();
  });

  it("stops one past it, saying how many it held", () => {
    expect(() => hold(BOUND * RAW_CEILING_FACTOR + 1)).toThrow(NodeBudgetExceeded);
    try {
      hold(BOUND * RAW_CEILING_FACTOR + 1);
    } catch (e) {
      expect((e as { count: number }).count).toBe(BOUND * RAW_CEILING_FACTOR + 1);
    }
  });

  it("stops a hostile chart whose every mark is at a non-finite spot before it is built whole", () => {
    // 1024 x 24 of +-1e300: every mark and label is removable, the scene is 4x the bound.
    const base = grid("line", 1024, 24, { segmentLabels: true });
    const hostile = {
      ...base,
      data: {
        ...base.data,
        series: base.data.series.map((s, k) => ({
          ...s,
          values: s.values.map((_, i) => ((i + k) % 2 ? 1e300 : -1e300)),
        })),
      },
    };
    const budgeted = 20_000;
    let held = 0;
    try {
      peak.held = 0;
      withNodeBudget(budgeted, () => buildChart(hostile));
    } catch (e) {
      expect(e).toBeInstanceOf(NodeBudgetExceeded);
      held = peak.held;
    }
    expect(held, "the build was not stopped").toBeGreaterThan(0);
    expect(held).toBeLessThanOrEqual(budgeted * RAW_CEILING_FACTOR + 1200);
  }, 120_000);
});

describe("the ceiling never refuses a scene that fits", () => {
  // Most of what these build is text the end passes cut: a width of 1 point clips every label.
  const CASES: [string, Make, number][] = [
    [
      "line, width 1, every label on",
      (n) => ({ ...grid("line", n, 40, { segmentLabels: true, totals: true }), width: 1 }),
      1500,
    ],
    ["line, width 6, segment labels", (n) => ({ ...grid("line", n, 40, { segmentLabels: true }), width: 6 }), 1500],
    [
      "clustered, width 1, segment labels",
      (n) => ({ ...grid("clustered", n, 40, { segmentLabels: true }), width: 1 }),
      2800,
    ],
  ];

  for (const [name, make, n0] of CASES)
    it(`${name}: not stopped where the scene it returns fits`, () => {
      const [just] = around(make, n0);
      const cfg = make(just);
      peak.held = 0;
      expect(fits(cfg)).toBe(true);
      expect(stopped(cfg), `${name} at ${just}`).toBe(false);
      expect(peak.held).toBeLessThanOrEqual(MAX_PART_IDS * RAW_CEILING_FACTOR);
    }, 300_000);

  it("the first case holds close to twice the bound, so a ceiling of 1.9 would have refused it", () => {
    const [name, make, n0] = CASES[0];
    const [just] = around(make, n0);
    peak.held = 0;
    expect(stopped(make(just)), name).toBe(false);
    expect(peak.held).toBeGreaterThan(1.9 * MAX_PART_IDS);
  }, 300_000);
});
