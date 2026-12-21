import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { NodeBudgetExceeded, withNodeBudget } from "../src/core/node-budget";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";
import { MAX_PART_IDS } from "../src/render/chart-tags";
import { SceneTooLargeError, buildStoredScene, isBuildable } from "../src/render/scene-limit";

/**
 * A combo's overlay lines (`drawComboLine`) never asked the node budget, so a combo whose estimate the
 * pre-build check admits built every line before `assertDrawable` refused it: 128 lines over 559
 * categories were ~214,000 nodes (6 to 16 s with +-1e300 values). Smooth values here, so the test is fast.
 */
function combo(C: number, S: number, nLines: number): ChartConfig {
  const base = sampleConfig("combo");
  const categories = Array.from({ length: C }, (_, i) => "c" + i);
  const series = Array.from({ length: S }, (_, k) => ({
    name: "s" + k,
    ...(k >= S - nLines ? { type: "line" as const } : {}),
    values: categories.map((_, i) => ((i * 7 + k * 13) % 100) + 0.5),
  }));
  return { ...base, data: { ...base.data, categories, series } } as ChartConfig;
}

function stop(cfg: ChartConfig): NodeBudgetExceeded | undefined {
  try {
    withNodeBudget(MAX_PART_IDS, () => buildChart(cfg));
  } catch (e) {
    if (e instanceof NodeBudgetExceeded) return e;
    throw e;
  }
  return undefined;
}

describe("combo overlay lines stop at the node budget", () => {
  it("559 x 256 with 128 line series is admitted, then stopped within the stated overshoot", () => {
    const cfg = combo(559, 256, 128);
    expect(isBuildable(cfg)).toBe(true);
    const e = stop(cfg);
    expect(e, "the build ran to the end").toBeInstanceOf(NodeBudgetExceeded);
    expect(e!.count).toBeGreaterThan(MAX_PART_IDS);
    expect(e!.count).toBeLessThanOrEqual(MAX_PART_IDS + 1200);
  });

  it("one 4096-category line series is checked per category, not per series", () => {
    // 20 columns put the base at ~82,000 nodes; each of the 20 lines then adds ~12,000 (a segment, a
    // marker and a label per category), so the bound falls inside the third line, not at its start.
    const e = stop(combo(4096, 40, 20));
    expect(e).toBeInstanceOf(NodeBudgetExceeded);
    expect(e!.count).toBeLessThanOrEqual(MAX_PART_IDS + 1200);
  });

  it("the guarded build refuses it with SceneTooLargeError", () => {
    expect(() => buildStoredScene(combo(559, 256, 128))).toThrow(SceneTooLargeError);
  });
});
