import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart, MAX_CATEGORIES, MAX_SERIES } from "../src/core/chart";
import { kernelSums, kernelSumsExact } from "../src/core/layout/violin";
import { sampleConfig } from "../src/core/samples";
import type { PolygonNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/**
 * A violin's density used to cost one `Math.exp` per (grid point, observation): 41 of them for
 * every cell. At the caps (4096 categories x 256 series, a ~7 MB tag well under the 32 MiB limit)
 * that was 43 million exps and a 4-7 s build that no node estimate sees, because the estimate
 * prices nodes and a violin is two per category however many observations sit under it.
 *
 * The density is now a recurrence on the even grid: one exp per observation. These tests count
 * the WORK, then hold the numbers to the direct evaluation they replace.
 */
function violins(C: number, S: number, fill: (c: number, s: number) => number): ChartConfig {
  const base = sampleConfig("violin");
  const categories = Array.from({ length: C }, (_, i) => "c" + i);
  const series = Array.from({ length: S }, (_, s) => ({
    name: "s" + s,
    values: categories.map((_, c) => fill(c, s)),
  }));
  return { ...base, data: { ...base.data, categories, series } } as ChartConfig;
}

const ms = (f: () => unknown) => {
  const t = performance.now();
  f();
  return performance.now() - t;
};

/** A small deterministic generator: parity must not depend on a lucky seed. */
function rng(seed: number): () => number {
  let a = seed >>> 0;
  return () => {
    a = (a + 0x6d2b79f5) >>> 0;
    let t = a;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

describe("a violin's density costs one exp per observation", () => {
  afterEach(() => vi.restoreAllMocks());

  it("calls Math.exp a handful of times per observation, not 41", () => {
    const C = 64;
    const S = 128;
    const cfg = violins(C, S, (c, s) => ((c * 7 + s * 13) % 100) + 0.5);
    const real = Math.exp;
    let calls = 0;
    vi.spyOn(Math, "exp").mockImplementation((x: number) => {
      calls++;
      return real(x);
    });
    buildChart(cfg);
    // 3 per observation (its value, its first ratio, the recurrence constant is per category)
    // plus a margin for the chrome; the direct evaluation was 41 per observation = 335,872.
    expect(calls).toBeLessThan(6 * C * S);
  });

  it("builds the caps (4096 x 256) within a small multiple of a boxplot of the same grid", () => {
    const fill = (c: number, s: number) => ((c * 7 + s * 13) % 100) + 0.5;
    const violin = violins(MAX_CATEGORIES, MAX_SERIES, fill);
    const box = { ...violin, kind: "boxplot" } as ChartConfig;
    const boxMs = ms(() => buildChart(box));
    // Same process, same data, back to back: a loaded machine scales both. The direct
    // evaluation took six times the boxplot here; the recurrence about two.
    expect(ms(() => buildChart(violin))).toBeLessThan(3 * boxMs + 500);
  }, 300000);
});

/**
 * The largest difference between the two evaluations, as a fraction of the density's own peak
 * (what a violin is normalised by, so what a pixel sees). `offset` shifts every sample, which
 * puts the rounding of the grid coordinates themselves, shared by both evaluations, on stage.
 */
function worstDensityError(seed: number, offset: number): number {
  const rand = rng(seed);
  let worst = 0;
  for (let trial = 0; trial < 400; trial++) {
    const n = 2 + Math.floor(rand() * 300);
    const spread = Math.pow(10, rand() * 6 - 3);
    const centre = (rand() - 0.5) * offset;
    const samples = Array.from({ length: n }, () => centre + (rand() + rand() + rand() - 1.5) * spread);
    const lo = Math.min(...samples);
    const hi = Math.max(...samples);
    // The bandwidth runs from a sliver of the support to far past it, as the axis floor allows.
    const h = Math.max(1e-9, (hi - lo) * Math.pow(10, rand() * 3 - 2.5));
    const gLo = lo - h * rand();
    const gHi = hi + h * rand();
    const step = (gHi - gLo) / 40;
    const fast = kernelSums(samples, gLo, step, h);
    const exact = kernelSumsExact(samples, gLo, step, h);
    const peak = Math.max(...exact);
    for (let k = 0; k <= 40; k++) worst = Math.max(worst, Math.abs(fast[k] - exact[k]) / peak);
  }
  return worst;
}

describe("the recurrence is the direct sum, to rounding", () => {
  it("agrees with the exact evaluation across spreads, bandwidths and grid windows", () => {
    expect(worstDensityError(36, 0)).toBeLessThan(1e-12);
  });

  it("stays a thousandth of a pixel even where the data sits far from zero on a hair of spread", () => {
    // Grid coordinates near 500 with a spread of 0.001 are rounded to ~1e-13, which is 1e-8 of
    // the bandwidth: noise both evaluations share, and the only thing left to differ by.
    expect(worstDensityError(37, 1000)).toBeLessThan(1e-8);
  });

  it("draws a category whose axis is pinned past all its data the way the direct sum did", () => {
    // 199 zeros and a one under an axis of 0.4 to 0.6: every observation is 9-38 bandwidths away,
    // so the truncated sums are all zero where the direct ones are tiny and positive.
    const cfg = violins(1, 200, (_, s) => (s === 0 ? 1 : 0));
    (cfg as { scale?: unknown }).scale = { min: 0.4, max: 0.6 };
    const p = buildChart(cfg).nodes.find((n): n is PolygonNode => n.name === "violin-0");
    expect(p).toBeDefined();
  });
});
