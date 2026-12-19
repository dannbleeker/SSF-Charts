import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { estimateNodeCount } from "../src/core/node-estimate";
import { CHART_KINDS, sampleConfig } from "../src/core/samples";
import { estimateOfficeShapes } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/** The sample resized to `C` categories and `S` series, its values reshaped to fit. */
function resized(base: ChartConfig, C: number, S: number): ChartConfig {
  const cats = Array.from({ length: C }, (_, i) => base.data.categories[i % base.data.categories.length] + String(i));
  const proto = base.data.series;
  const series = Array.from({ length: S }, (_, s) => {
    const p = proto[s % proto.length];
    return { ...p, name: `${p.name}${s}`, values: cats.map((_, i) => p.values[i % p.values.length]) };
  });
  return { ...base, data: { ...base.data, categories: cats, series } } as ChartConfig;
}

const variants: Partial<ChartConfig["decorations"]>[] = [
  {},
  { segmentLabels: true, totals: true, seriesLabels: true, valueAxis: true, categoryAxis: true },
  { smooth: true, segmentLabels: true },
];

describe("estimateNodeCount is an upper bound on what buildChart draws", () => {
  for (const { kind } of CHART_KINDS) {
    it(kind, () => {
      const base = sampleConfig(kind);
      for (const [C, S] of [
        [1, 1],
        [3, 2],
        [12, 3],
        [24, 10],
        [60, 5],
        [150, 4],
      ]) {
        for (const decorations of variants) {
          for (const horizontal of [false, true]) {
            const cfg = { ...resized(base, C, S), horizontal, decorations: { ...base.decorations, ...decorations } };
            let scene;
            try {
              scene = buildChart(cfg);
            } catch {
              continue; // a refusal draws nothing
            }
            const drawn = Math.max(scene.nodes.length, estimateOfficeShapes(scene));
            expect(
              estimateNodeCount(cfg),
              `${kind} ${C}x${S} ${JSON.stringify(decorations)} h=${horizontal}`,
            ).toBeGreaterThanOrEqual(drawn);
          }
        }
      }
    });
  }
  it("small multiples", () => {
    const cfg = { ...resized(sampleConfig("clustered"), 12, 6), multiples: {} } as ChartConfig;
    const sc = buildChart(cfg);
    expect(estimateNodeCount(cfg)).toBeGreaterThanOrEqual(sc.nodes.length);
  });
  it("is instant at the caps", () => {
    const cfg = resized(sampleConfig("line"), 4096, 256);
    const t = performance.now();
    const n = estimateNodeCount(cfg);
    // Measured 0.2 ms cold. Building the same grid takes seconds, so 100 ms still tells them apart on a loaded box.
    expect(performance.now() - t).toBeLessThan(100);
    expect(n).toBeGreaterThan(131072);
  });
  it("survives a malformed config", () => {
    expect(estimateNodeCount({ kind: "line" } as unknown as ChartConfig)).toBeLessThan(1000);
    expect(
      estimateNodeCount({ kind: "nope", data: { categories: "x", series: 3 } } as unknown as ChartConfig),
    ).toBeLessThan(1000);
  });
});
