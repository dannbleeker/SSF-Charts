import { describe, expect, it } from "vitest";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig, ChartKind } from "../src/core/types";
import { MAX_PART_IDS } from "../src/render/chart-tags";
import { PLACEHOLDER_ESTIMATE, SceneTooLargeError, buildStoredScene, isBuildable } from "../src/render/scene-limit";

/**
 * `PREBUILD_SLACK` divides the node estimate by 6 to 13, so a grid whose real scene is 1.3 to 1.7 times
 * the bound is admitted, built whole (with +-1e300 values every label is a 300-digit number: up to 5 s
 * for a grid just past the bound, 22 s at the widest), and only then refused by `assertDrawable`. The
 * build now runs under a node budget of `MAX_PART_IDS`, so these refuse as soon as the scene passes it.
 * What a refusal costs in work is counted in `node-budget.test.ts`; this file pins the behaviour at
 * the door every stored config goes through: a scene past the bound is refused, one inside it is built.
 */
function grid(
  kind: ChartKind,
  C: number,
  S: number,
  value = (i: number, k: number) => ((i * 7 + k * 13) % 100) + 0.5,
): ChartConfig {
  const base = sampleConfig(kind);
  const categories = Array.from({ length: C }, (_, i) => "c" + i);
  const series = Array.from({ length: S }, (_, k) => ({
    name: "s" + k,
    values: categories.map((_, i) => value(i, k)),
  }));
  return { ...base, data: { ...base.data, categories, series } } as ChartConfig;
}

/** Grids the default estimate admits and the finished scene exceeds: [kind, categories, series]. */
const ADMITTED_THEN_REFUSED: [ChartKind, number, number][] = [
  ["clustered", 2950, 64],
  ["stacked", 2950, 64],
  ["stacked100", 2950, 64],
  ["waterfall", 2600, 64],
  ["mekko", 2950, 64],
  ["combo", 2200, 64],
  ["line", 1490, 64],
  ["area", 1490, 64],
  ["heatmap", 3300, 64],
];

describe("a stored config the estimate admits but the scene exceeds is refused by the build", () => {
  for (const [kind, C, S] of ADMITTED_THEN_REFUSED) {
    it(`${kind} ${C} x ${S}: admitted by the estimate, refused while building`, () => {
      const cfg = grid(kind, C, S);
      expect(isBuildable(cfg), "the estimate must admit it, or this tests the pre-build check").toBe(true);
      expect(() => buildStoredScene(cfg)).toThrow(SceneTooLargeError);
    });
  }

  it("a jittered boxplot's dots count too (700 x 256, admitted)", () => {
    const cfg = { ...grid("boxplot", 700, 256), boxplot: { jitter: true } } as ChartConfig;
    expect(() => buildStoredScene(cfg, PLACEHOLDER_ESTIMATE)).toThrow(SceneTooLargeError);
  });

  // +-1e300 values make every label a 300-digit number, so a full-size grid costs ~5 s to build. Four of them
  // in one test timed out at 20 s on a loaded host. The property is that the budget stops such a build at
  // its bound, whatever the labels cost, so it is proved on grids a tenth of the size under a smaller
  // bound (what is counted is the nodes held at the stop), and once through the door at full size.
  const EXTREME = (i: number, k: number) => ((i + k) % 2 ? 1e300 : -1e300);
  const SMALL_BOUND = 12_000;
  for (const [kind, C, S] of ADMITTED_THEN_REFUSED.slice(0, 4))
    it(`a ${kind} grid with +-1e300 values is stopped at a bound of ${SMALL_BOUND} nodes`, async () => {
      // Absent before the budget existed; read here so that case is an assertion, not an import error.
      const nb = await import("../src/core/node-budget").catch(() => null);
      expect(nb, "there is no node budget to stop the build").not.toBeNull();
      const { buildChart } = await import("../src/core/chart");
      const cfg = grid(kind, Math.round(C / 10), S, EXTREME);
      let stopped = -1;
      try {
        nb!.withNodeBudget(SMALL_BOUND, () => buildChart(cfg));
      } catch (e) {
        if (!(e instanceof nb!.NodeBudgetExceeded)) throw e;
        stopped = e.count;
      }
      expect(stopped, "the build ran to the end").toBeGreaterThan(SMALL_BOUND);
      expect(stopped).toBeLessThanOrEqual(SMALL_BOUND + 1200);
    });

  it("a full-size grid with +-1e300 values is refused alike", () => {
    const cfg = grid("clustered", 2950, 64, EXTREME);
    expect(() => buildStoredScene(cfg)).toThrow(SceneTooLargeError);
  });
});

describe("a scene inside the bound is still built", () => {
  const draws: [ChartKind, number, number][] = [
    ["clustered", 1900, 64],
    ["stacked", 1900, 64],
    ["waterfall", 1900, 64],
    ["line", 1000, 64],
    ["heatmap", 1900, 64],
    ["combo", 1500, 64],
    ["mekko", 1900, 64],
  ];
  for (const [kind, C, S] of draws) {
    it(`${kind} ${C} x ${S} builds and stays under ${MAX_PART_IDS} nodes`, () => {
      const scene = buildStoredScene(grid(kind, C, S), PLACEHOLDER_ESTIMATE);
      expect(scene.nodes.length).toBeGreaterThan(10_000);
      expect(scene.nodes.length).toBeLessThanOrEqual(MAX_PART_IDS);
    });
  }
});
