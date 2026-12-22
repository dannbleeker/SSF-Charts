import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { estimateNodeCount } from "../src/core/node-estimate";
import { estimateOfficeShapes } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

const mk = (C: number, S: number, boxplot: object, heavy: boolean, groups = 1, horizontal = false): ChartConfig =>
  ({
    kind: "boxplot",
    width: 960,
    height: 540,
    horizontal,
    boxplot,
    decorations: { segmentLabels: true, totals: true, valueAxis: true, categoryAxis: true },
    data: {
      categories: Array.from({ length: C }, (_, i) => `G${i}`),
      series: Array.from({ length: S }, (_, k) => ({
        name: groups > 1 ? `s${k}|g${k % groups}` : `s${k}`,
        values: Array.from({ length: C }, (_, i) =>
          heavy ? (k % 7 === 0 ? 1000 + k : 1) : ((i * 7 + k * 13) % 97) + 1,
        ),
      })),
    },
  }) as unknown as ChartConfig;

const drawnOf = (cfg: ChartConfig) => {
  const sc = buildChart(cfg);
  return Math.max(sc.nodes.length, estimateOfficeShapes(sc));
};

describe("a boxplot's estimate prices its observation dots", () => {
  it("is an upper bound across jitter, outliers, groups and orientation", () => {
    for (const [C, S] of [
      [1, 1],
      [3, 5],
      [12, 3],
      [20, 40],
      [100, 10],
      [300, 30],
    ])
      for (const o of [
        {},
        { jitter: true },
        { jitter: true, showMean: true },
        { meanSd: true, jitter: true },
        { whiskers: "minmax" },
      ])
        for (const heavy of [false, true])
          for (const groups of [1, 3])
            for (const horizontal of [false, true]) {
              const cfg = mk(C, S, o, heavy, groups, horizontal);
              expect(
                estimateNodeCount(cfg),
                `${C}x${S} ${JSON.stringify(o)} heavy=${heavy} g=${groups} h=${horizontal}`,
              ).toBeGreaterThanOrEqual(drawnOf(cfg));
            }
  });
  it("sizes a jittered sample by its observations: 1000 x 256 is over the 131,072 shape limit", () => {
    const cfg = mk(1000, 256, { jitter: true }, false);
    expect(estimateNodeCount(cfg)).toBeGreaterThan(131072);
    expect(estimateNodeCount(cfg)).toBeGreaterThanOrEqual(drawnOf(cfg));
  });
  it("past the cheap bound the estimate is close to the drawn count, so a finite slack is enough", () => {
    for (const [o, heavy] of [
      [{}, false],
      [{ jitter: true }, false],
      [{}, true],
    ] as const) {
      const cfg = mk(500, 200, o, heavy);
      const ratio = estimateNodeCount(cfg) / drawnOf(cfg);
      expect(ratio, JSON.stringify(o)).toBeGreaterThanOrEqual(1);
      expect(ratio, JSON.stringify(o)).toBeLessThan(1.6);
    }
  });
  it("an ordinary big boxplot (few outliers) is not priced as if every cell were a dot", () => {
    const cfg = mk(1000, 256, {}, false);
    expect(estimateNodeCount(cfg)).toBeLessThan(131072);
  });
});

const summaryRows = (C: number, groups: number, boxplot: object, extra: object = {}, names?: string[]): ChartConfig => {
  const rows = names ?? ["Min", "Q1", "Median", "Q3", "Max", "Mean", "Outlier", "Outlier 2"];
  return {
    kind: "boxplot",
    width: 960,
    height: 540,
    boxplot,
    ...extra,
    data: {
      categories: Array.from({ length: C }, (_, i) => `G${i}`),
      series: Array.from({ length: groups }, (_, k) =>
        rows.map((n, i) => ({
          name: groups > 1 ? `${n}|g${k}` : n,
          values: Array.from({ length: C }, (_, c) => 10 * (i + 1) + (c % 7)),
        })),
      ).flat(),
    },
  } as unknown as ChartConfig;
};

describe("a boxplot's estimate prices the nodes a box draws, so the prebuild slack does not refuse it", () => {
  it("stays within 1.0 .. 1.5 of the drawn count across jitter, outliers, notch, mean, groups and orientation", () => {
    let worst = 0;
    const bad: string[] = [];
    for (const o of [
      {},
      { showMean: true, notch: true },
      { jitter: true, showMean: true, notch: true },
      { meanSd: true },
    ])
      for (const ex of [{}, { horizontal: true }, { decorations: { segmentLabels: true, totals: true } }]) {
        const cases: [string, ChartConfig][] = [
          ["summary 2000x6", summaryRows(2000, 6, o, ex)],
          ["summary+mean 2500x6", summaryRows(2500, 6, o, ex, ["Min", "Q1", "Median", "Q3", "Max"])],
          ["raw 700x60 g3", mk(700, 60, o, false, 3, !!(ex as { horizontal?: boolean }).horizontal)],
          ["raw 300x30 g15", mk(300, 30, o, true, 15, !!(ex as { horizontal?: boolean }).horizontal)],
        ];
        for (const [label, cfg] of cases) {
          const est = estimateNodeCount(cfg);
          if (est <= 60000) continue;
          const r = est / drawnOf(cfg);
          worst = Math.max(worst, r);
          if (!(r >= 1 && r <= 1.5))
            bad.push(`${label} ${JSON.stringify(o)} ${JSON.stringify(ex)}: ratio ${r.toFixed(2)}`);
        }
      }
    console.log("worst estimate/drawn ratio", worst.toFixed(3));
    expect(bad).toEqual([]);
  }, 180000);
});

describe("a boxplot's estimate never throws on a malformed stored config", () => {
  const withValues = (bad: unknown) => {
    const cfg = mk(4096, 3, {}, false, 3) as unknown as { data: { series: { values: unknown }[] } };
    cfg.data.series[0].values = bad;
    return cfg as unknown as ChartConfig;
  };
  for (const [label, bad] of [
    ["number", 5],
    ["object", {}],
    ["boolean", true],
    ["undefined", undefined],
    ["string", "abc"],
    ["null", null],
  ] as const)
    it(`series values = ${label}, past the cheap bound`, () => {
      expect(() => estimateNodeCount(withValues(bad))).not.toThrow();
    });

  it("random malformed configs, any kind, never throw", () => {
    let seed = 7;
    const rnd = () => (seed = (seed * 1103515245 + 12345) & 0x7fffffff) / 0x7fffffff;
    const junk = (): unknown =>
      [undefined, null, 5, "abc", true, {}, [], [1, null, "x"], { length: 9 }, [[1]]][Math.floor(rnd() * 10)];
    for (let n = 0; n < 400; n++) {
      const C = Math.floor(rnd() * 5000);
      const series = Array.from({ length: Math.floor(rnd() * 8) }, () =>
        rnd() < 0.3
          ? junk()
          : {
              name: rnd() < 0.3 ? junk() : `a|g${Math.floor(rnd() * 3)}`,
              values: rnd() < 0.4 ? junk() : Array(C).fill(1),
            },
      );
      const cfg = {
        kind: ["boxplot", "clustered", "heatmap", "treemap", "bogus", junk()][Math.floor(rnd() * 6)],
        boxplot: rnd() < 0.3 ? junk() : { jitter: rnd() < 0.5 },
        decorations: rnd() < 0.2 ? junk() : undefined,
        data:
          rnd() < 0.1
            ? junk()
            : { categories: rnd() < 0.2 ? junk() : Array(C).fill("c"), series: rnd() < 0.1 ? junk() : series },
      } as unknown as ChartConfig;
      expect(() => estimateNodeCount(cfg), JSON.stringify(cfg).slice(0, 200)).not.toThrow();
    }
  });
});
