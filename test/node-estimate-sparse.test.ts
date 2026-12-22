import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { estimateNodeCount } from "../src/core/node-estimate";
import { sampleConfig } from "../src/core/samples";
import { estimateOfficeShapes } from "../src/core/scene";
import { PREBUILD_ESTIMATE } from "../src/render/scene-limit";
import type { ChartConfig, ChartKind } from "../src/core/types";

/** A `C` x `S` grid of which one cell in `every` holds a value (and the rest are blank). */
function sparse(kind: ChartKind, C: number, S: number, every: number, deco: object = {}): ChartConfig {
  const base = sampleConfig(kind);
  const cats = Array.from({ length: C }, (_, i) => "c" + i);
  const series = Array.from({ length: S }, (_, s) => ({
    name: "s" + s,
    values: cats.map((_, c) => ((c + s) % every === 0 ? 1 + ((s * 7 + c) % 9) : null)),
  }));
  return { ...base, data: { categories: cats, series }, decorations: { ...base.decorations, ...deco } } as ChartConfig;
}

const kinds: ChartKind[] = ["clustered", "stacked", "stacked100", "line"];
const loud = {
  segmentLabels: true,
  totals: true,
  seriesLabels: true,
  valueAxis: true,
  categoryAxis: true,
  gridlines: true,
};

describe("estimateNodeCount counts the cells that hold values, not the grid", () => {
  it("a legitimate sparse clustered 4096 x 60 chart is not refused pre-build", () => {
    const cfg = sparse("clustered", 4096, 60, 20);
    const sc = buildChart(cfg);
    const drawn = Math.max(sc.nodes.length, estimateOfficeShapes(sc));
    expect(drawn).toBeLessThanOrEqual(131072);
    expect(PREBUILD_ESTIMATE(cfg), `drawn ${drawn}`).toBeLessThanOrEqual(131072);
  }, 180000);
  it("is still an upper bound on sparse grids, for the kinds that count filled cells", () => {
    for (const kind of kinds) {
      for (const [C, S, every] of [
        [12, 3, 2],
        [60, 5, 7],
        [150, 4, 10],
        [40, 20, 20],
        [30, 6, 1000],
        [25, 8, 3],
      ]) {
        for (const deco of [{}, loud, { smooth: true, segmentLabels: true }]) {
          for (const horizontal of [false, true]) {
            const cfg = { ...sparse(kind, C, S, every, deco), horizontal };
            let scene;
            try {
              scene = buildChart(cfg);
            } catch {
              continue;
            }
            const drawn = Math.max(scene.nodes.length, estimateOfficeShapes(scene));
            expect(estimateNodeCount(cfg), `${kind} ${C}x${S}/${every} h=${horizontal}`).toBeGreaterThanOrEqual(drawn);
          }
        }
      }
    }
  }, 120000);
  it("a full grid is priced as before, and an empty one is cheaper", () => {
    const full = sparse("clustered", 100, 10, 1);
    const empty = sparse("clustered", 100, 10, 1e9);
    expect(estimateNodeCount(full)).toBe(600 + 12 * 100 + 12 * 10 + 1000 * 8);
    expect(estimateNodeCount(empty)).toBeLessThan(estimateNodeCount(full));
  });
});
