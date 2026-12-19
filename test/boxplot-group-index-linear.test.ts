import { describe, expect, it } from "vitest";
import { buildChart, MAX_CATEGORIES, MAX_SERIES } from "../src/core/chart";
import { estimateNodeCount } from "../src/core/node-estimate";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";

/**
 * A grouped boxplot's rows are named "Min|g0" ... "Min|g255": 256 groups of one row. The box of
 * each (group, category) used to filter every row by its group - groups x categories x rows - and
 * `estimateNodeCount` ran that exact work before `buildChart` ran it again: about 18 s of the
 * estimate alone at 1024 x 256 and 81 s at the caps (4096 x 256), for a config of a few MB.
 */
function grouped(C: number, S: number, groups: number, fill: (c: number, s: number) => number | null): ChartConfig {
  const base = sampleConfig("boxplot");
  const categories = Array.from({ length: C }, (_, i) => "c" + i);
  const series = Array.from({ length: S }, (_, s) => ({
    name: `Min|g${s % groups}`,
    values: categories.map((_, c) => fill(c, s)),
  }));
  return { ...base, data: { ...base.data, categories, series } } as ChartConfig;
}

const ms = (f: () => unknown) => {
  const t = performance.now();
  f();
  return performance.now() - t;
};

describe("a grouped boxplot with many groups is linear in its grid", () => {
  it("estimates and builds in time comparable to a plain clustered chart of the same grid", () => {
    const C = 512;
    const hostile = grouped(C, MAX_SERIES, MAX_SERIES, () => null);
    const plain = { ...hostile, kind: "clustered" } as ChartConfig;
    const base = Math.max(
      ms(() => buildChart(plain)),
      50,
    );
    // The floor keeps a loaded machine from failing a fast run; the old cost was ~9 s here.
    const bound = 1000 + 20 * base;
    expect(ms(() => estimateNodeCount(hostile))).toBeLessThan(bound);
    expect(ms(() => buildChart(hostile))).toBeLessThan(bound);
  }, 120000);

  it("the caps (4096 x 256, every row its own group) are estimated and built in seconds, and the estimate holds", () => {
    const cfg = grouped(MAX_CATEGORIES, MAX_SERIES, MAX_SERIES, () => null);
    let estimate = 0;
    expect(ms(() => (estimate = estimateNodeCount(cfg)))).toBeLessThan(10000);
    let nodes = 0;
    expect(ms(() => (nodes = buildChart(cfg).nodes.length))).toBeLessThan(10000);
    expect(estimate).toBeGreaterThanOrEqual(nodes);
  }, 300000);
});
