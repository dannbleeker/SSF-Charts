import { afterEach, describe, expect, it, vi } from "vitest";
import { buildChart } from "../src/core/chart";
import { kernelSums, kernelSumsExact, kernelSumsFar } from "../src/core/layout/violin";
import { sampleConfig } from "../src/core/samples";
import type { PolygonNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/**
 * A pinned axis that clips a whole category (bimodal data, an axis pinned in the gap between the modes)
 * leaves every observation beyond the recurrence's reach, so the sums were all zero and the violin fell
 * back to one `Math.exp` per (grid point, observation): 41 per observation, ~4.2 s for 4096 categories x
 * 256 series against 0.9 s on an axis that does not clip. The fallback now enters each observation at its
 * nearest grid point and walks outward with the recurrence, so it costs a few exps per observation.
 */
function bimodal(C: number, S: number, scale?: { min: number; max: number }): ChartConfig {
  const base = sampleConfig("violin");
  const categories = Array.from({ length: C }, (_, i) => "c" + i);
  const series = Array.from({ length: S }, (_, s) => ({
    name: "s" + s,
    values: categories.map(() => (s === 0 ? 100 : 0)),
  }));
  return { ...base, ...(scale ? { scale } : {}), data: { ...base.data, categories, series } } as ChartConfig;
}

const countExps = (f: () => unknown): number => {
  const real = Math.exp;
  let calls = 0;
  vi.spyOn(Math, "exp").mockImplementation((x: number) => {
    calls++;
    return real(x);
  });
  f();
  return calls;
};

describe("a category the pinned axis clips costs a few exps per observation", () => {
  afterEach(() => vi.restoreAllMocks());

  it("bimodal data on an axis pinned in the gap: under 5 exps per observation, not 41", () => {
    const C = 16;
    const S = 256;
    const calls = countExps(() => buildChart(bimodal(C, S, { min: 30, max: 60 })));
    // 3 per observation plus a constant per category; the direct fallback was 41 * C * S = 168,000.
    expect(calls).toBeLessThan(5 * C * S);
  });

  it("the work does not grow with the observations' distance", () => {
    const near = countExps(() => buildChart(bimodal(8, 128, { min: 30, max: 60 })));
    const far = countExps(() => buildChart(bimodal(8, 128, { min: 1e6, max: 1e6 + 30 })));
    expect(far).toBeLessThan(near * 1.1 + 100);
  });

  it("still draws a violin for every category", () => {
    const polys = buildChart(bimodal(6, 64, { min: 30, max: 60 })).nodes.filter(
      (n): n is PolygonNode => n.kind === "polygon",
    );
    expect(polys.length).toBe(6);
    for (const p of polys) for (const q of p.points) expect(Number.isFinite(q.x) && Number.isFinite(q.y)).toBe(true);
  });
});

describe("kernelSumsFar agrees with the direct sum wherever that is representable", () => {
  function check(samples: number[], gLo: number, step: number, h: number): { peak: number; zmin: number } {
    const exact = kernelSumsExact(samples, gLo, step, h);
    const { sums, zmin } = kernelSumsFar(samples, gLo, step, h);
    const scale = Math.exp(-0.5 * zmin * zmin);
    const peak = Math.max(...exact);
    expect(peak).toBeGreaterThan(0);
    for (let k = 0; k <= 40; k++) expect(Math.abs(sums[k] * scale - exact[k])).toBeLessThanOrEqual(1e-12 * peak);
    return { peak, zmin };
  }

  it("on the 255 zeros and a 100 behind a 30..60 axis", () => {
    const samples = [100, ...new Array<number>(255).fill(0)];
    const { zmin } = check(samples, 30, 30 / 40, 2.17);
    expect(zmin).toBeGreaterThan(9);
    expect(kernelSums(samples, 30, 30 / 40, 2.17).some((v) => v > 0)).toBe(false);
  });

  it("on scattered clusters on either side of the window", () => {
    let a = 12345;
    const rnd = () => (a = (Math.imul(a, 1664525) + 1013904223) >>> 0) / 4294967296;
    for (let trial = 0; trial < 40; trial++) {
      const samples = Array.from({ length: 30 }, () => (rnd() < 0.5 ? -(12 + rnd() * 10) : 12 + rnd() * 10 + 3));
      check(samples, 0, 3 / 40, 1);
    }
  });

  it("past 38.6 bandwidths, where the direct sum is all 0, it keeps the shape", () => {
    const samples = [1000, 1000.5, 1001];
    expect(kernelSumsExact(samples, 0, 1 / 40, 0.5).every((v) => v === 0)).toBe(true);
    const { sums } = kernelSumsFar(samples, 0, 1 / 40, 0.5);
    expect(Math.max(...sums)).toBe(1);
    expect(sums[40]).toBe(1);
  });
});
