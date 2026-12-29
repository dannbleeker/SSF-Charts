import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { CHART_KINDS, sampleConfig } from "../src/core/samples";
import { estimateOfficeShapes } from "../src/core/scene";
import type { ChartConfig, ChartKind } from "../src/core/types";
import { MAX_PART_IDS } from "../src/render/chart-tags";
import { PREBUILD_ESTIMATE, PREBUILD_SLACK } from "../src/render/scene-limit";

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

/** The sample's own series (their names are how scatter, gantt and candlestick find their columns), more categories, plus `extra` unused series. */
function grown(base: ChartConfig, C: number, extra: number): ChartConfig {
  const cats = Array.from({ length: C }, (_, i) => base.data.categories[i % base.data.categories.length] + String(i));
  const fill = (p: { values: (number | null)[] }) => cats.map((_, i) => p.values[i % p.values.length]);
  const own = base.data.series.map((p) => ({ ...p, values: fill(p) }));
  const more = Array.from({ length: extra }, (_, s) => ({
    ...base.data.series[0],
    name: `Extra${s}`,
    values: fill(base.data.series[0]),
  }));
  return { ...base, data: { ...base.data, categories: cats, series: [...own, ...more] } } as ChartConfig;
}

const drawn = (cfg: ChartConfig): number => {
  const scene = buildChart(cfg);
  return Math.max(scene.nodes.length, estimateOfficeShapes(scene));
};

const kinds = CHART_KINDS.map((k) => k.kind);
// The boxplot has a finite slack but is swept on its own below: without jitter it draws a few nodes per
// category and its estimate is far over, which is harmless; with jitter it draws a dot per observation.
const finite = kinds.filter((k) => Number.isFinite(PREBUILD_SLACK[k]) && k !== "boxplot");
const unbounded = kinds.filter((k) => !Number.isFinite(PREBUILD_SLACK[k]));

describe("the boxplot, whose dots make it the one per-category kind that can pass the bound", () => {
  const base = sampleConfig("boxplot");
  const withJitter = (cfg: ChartConfig, jitter: boolean) =>
    ({ ...cfg, boxplot: { ...cfg.boxplot, jitter } }) as ChartConfig;
  it("never refuses, before the build, a chart the exact check accepts", () => {
    for (const [C, S] of [
      [100, 100],
      [200, 6],
      [500, 50],
      [1000, 20],
      [1000, 100],
      [2000, 10],
      [4096, 4],
    ])
      for (const jitter of [false, true]) {
        const cfg = withJitter(resized(base, C, S), jitter);
        if (PREBUILD_ESTIMATE(cfg) > MAX_PART_IDS)
          expect(drawn(cfg), `${C}x${S} jitter=${jitter}`).toBeGreaterThan(MAX_PART_IDS);
      }
  });
  it("refuses a 4096 x 256 chart with jitter, and admits the same grid without it", () => {
    expect(PREBUILD_ESTIMATE(withJitter(resized(base, 4096, 256), true))).toBeGreaterThan(MAX_PART_IDS);
    expect(PREBUILD_ESTIMATE(withJitter(resized(base, 4096, 256), false))).toBeLessThanOrEqual(MAX_PART_IDS);
  });
});

/** A boxplot given as five summary rows (Min, Q1, Median, Q3, Max), one value per category: no samples, so no dots. */
function summaryRows(C: number): ChartConfig {
  const categories = Array.from({ length: C }, (_, i) => "C" + i);
  const series = ["Min", "Q1", "Median", "Q3", "Max"].map((name, k) => ({
    name,
    values: categories.map((_, i) => 10 * (k + 1) + (i % 7)),
  }));
  return { kind: "boxplot", width: 960, height: 540, data: { categories, series } } as ChartConfig;
}

describe("the radar and the summary-row boxplot, swept at the sizes where the bound is near", () => {
  // Measured 2026-12-24: the radar's estimate runs 5.5 to 6.1 times over what it draws from 100 x 100 up to
  // 4096 x 256 (8 to 30 times over on a few dozen cells, where nothing is near the bound), the summary-row boxplot
  // 1.02 times at 4096 categories and 2.6 to 3.1 below. A radar of 4096 x 8 draws 77,843 nodes, estimates 63,295
  // once scaled and is built; 4096 x 18 draws 159,783 and is refused.
  // With the axis it was measured on: the one these values would get has a ring more.
  const radar = { ...sampleConfig("radar"), scale: { min: 0, max: 5 } };
  const grid = (C: number, S: number) => resized(radar, C, S);
  it("radar: the scaled estimate stays under what is drawn, and a grid that fits is not refused", () => {
    for (const [C, S] of [
      [100, 100],
      [1000, 20],
      [4096, 4],
      [4096, 8],
      [4096, 12],
      [4096, 14],
    ]) {
      const cfg = grid(C, S);
      expect(PREBUILD_ESTIMATE(cfg), `radar ${C}x${S}`).toBeLessThanOrEqual(drawn(cfg));
      expect(PREBUILD_ESTIMATE(cfg), `radar ${C}x${S} fits`).toBeLessThanOrEqual(MAX_PART_IDS);
      expect(drawn(cfg), `radar ${C}x${S}`).toBeLessThanOrEqual(MAX_PART_IDS);
    }
  });
  it("radar: what the estimate refuses the exact check refuses too", () => {
    for (const S of [16, 18, 24]) {
      const cfg = grid(4096, S);
      if (PREBUILD_ESTIMATE(cfg) > MAX_PART_IDS) expect(drawn(cfg), `radar 4096x${S}`).toBeGreaterThan(MAX_PART_IDS);
    }
    expect(PREBUILD_ESTIMATE(grid(4096, 24))).toBeGreaterThan(MAX_PART_IDS);
  });
  it("boxplot with summary rows: never refused, and none can reach the bound", () => {
    // Its slack (1.5) is the jitter's; here the estimate is 2.6 to 3.1 times over below 2000 categories and 1.02 at
    // 4096, and what is drawn at the grid cap (24,577) is a fifth of the bound, so there is nothing to refuse.
    for (const C of [100, 500, 1000, 2000, 4096]) {
      const cfg = summaryRows(C);
      expect(PREBUILD_ESTIMATE(cfg), `summary boxplot ${C}`).toBeLessThanOrEqual(MAX_PART_IDS);
      expect(drawn(cfg), `summary boxplot ${C}`).toBeLessThanOrEqual(MAX_PART_IDS);
    }
  });
});

describe("the pre-build estimate never refuses a chart the exact check accepts", () => {
  it("has a slack for every kind", () => {
    expect(Object.keys(PREBUILD_SLACK).sort()).toEqual([...kinds].sort() as ChartKind[]);
  });

  for (const kind of finite) {
    it(`${kind}: the scaled estimate stays under what is drawn, at every size that matters`, () => {
      const base = sampleConfig(kind);
      for (const [C, S] of [
        [100, 100],
        [500, 50],
        [1000, 20],
        [2000, 10],
        [4096, 4],
      ]) {
        for (const decorations of [{}, { segmentLabels: true, totals: true, seriesLabels: true, valueAxis: true }]) {
          for (const horizontal of [false, true]) {
            const cfg = { ...resized(base, C, S), horizontal, decorations: { ...base.decorations, ...decorations } };
            expect(
              PREBUILD_ESTIMATE(cfg),
              `${kind} ${C}x${S} h=${horizontal} ${JSON.stringify(decorations)}`,
            ).toBeLessThanOrEqual(drawn(cfg));
          }
        }
      }
    });
  }

  it("a 1000 x 20 chart of every kind is admitted (the realistic ceiling)", () => {
    for (const kind of kinds) {
      expect(PREBUILD_ESTIMATE(resized(sampleConfig(kind), 1000, 20)), kind).toBeLessThanOrEqual(MAX_PART_IDS);
    }
  });

  it("a 4096 x 256 chart is refused for every kind that can reach the bound", () => {
    for (const kind of finite) {
      expect(PREBUILD_ESTIMATE(resized(sampleConfig(kind), 4096, 256)), kind).toBeGreaterThan(MAX_PART_IDS);
    }
  });

  for (const kind of unbounded) {
    it(`${kind}: draws too little at the grid caps to ever pass the bound, so it is never refused before the build`, () => {
      const base = sampleConfig(kind);
      expect(drawn(grown(base, 4096, 0))).toBeLessThan(MAX_PART_IDS);
      expect(drawn(grown(base, 4096, 253))).toBeLessThan(MAX_PART_IDS);
      expect(drawn(resized(base, 4096, 256))).toBeLessThan(MAX_PART_IDS);
      expect(PREBUILD_ESTIMATE(resized(base, 4096, 256))).toBe(0);
      // Three builds at the grid caps: the slowest, a bubble's, takes 13 s on a usual CI machine and 21 s on a slow one.
    }, 60_000);
  }
});
