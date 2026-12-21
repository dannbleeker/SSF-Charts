import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { kernelSums, kernelSumsFar } from "../src/core/layout/violin";
import { sampleConfig } from "../src/core/samples";
import type { PolygonNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/**
 * How far down in magnitude a violin is drawn, and what a sample that is not a number does to its sums.
 *
 * Round 36 said violins draw down to 1e-300. They do not on the default axis: the value axis collapses
 * near 1e-102 and no violin is drawn (as before round 36). They do draw there on a PINNED axis, which
 * is the only way the bandwidth's standard-deviation rescale (data below 1e-150) is ever reached.
 */
const violinOf = (mag: number, scale?: { min: number; max: number }): ChartConfig => {
  const base = sampleConfig("violin");
  const categories = ["a", "b"];
  const series = Array.from({ length: 20 }, (_, k) => ({
    name: "s" + k,
    values: categories.map((_, i) => (((k * 7 + i) % 13) + 1) * mag),
  }));
  return { ...base, ...(scale ? { scale } : {}), data: { ...base.data, categories, series } } as ChartConfig;
};
const polygons = (cfg: ChartConfig): PolygonNode[] =>
  buildChart(cfg).nodes.filter((n): n is PolygonNode => n.kind === "polygon");

describe("a violin's reach in magnitude", () => {
  it("is drawn at 1e-90 on the default axis and not at 1e-110", () => {
    expect(polygons(violinOf(1e-90)).length).toBe(2);
    expect(polygons(violinOf(1e-110)).length).toBe(0);
  });

  for (const mag of [1e-110, 1e-160, 1e-200, 1e-300])
    it(`is drawn at ${mag} on a pinned axis, in the shape it has at 1`, () => {
      const a = polygons(violinOf(1, { min: 0, max: 14 }));
      const b = polygons(violinOf(mag, { min: 0, max: 14 * mag }));
      expect(b.length).toBe(2);
      for (let i = 0; i < a.length; i++) {
        expect(b[i].points.length).toBe(a[i].points.length);
        for (let j = 0; j < a[i].points.length; j++) {
          expect(b[i].points[j].x).toBeCloseTo(a[i].points[j].x, 3);
          expect(b[i].points[j].y).toBeCloseTo(a[i].points[j].y, 3);
        }
      }
    });
});

describe("a sample that is not a number leaves the kernel sums alone", () => {
  const clean = [3, 4, 5, 9, 11];
  const dirty = [3, NaN, 4, 5, Infinity, 9, -Infinity, 11];
  const args = [0, 0.5, 1] as const;
  for (const [name, fn] of [
    ["kernelSums", (s: number[]) => kernelSums(s, ...args)],
    ["kernelSumsFar", (s: number[]) => kernelSumsFar(s, 30, 0.5, 1).sums],
  ] as const)
    it(`${name} has no stray property and the same sums without them`, () => {
      const sums = fn(dirty);
      expect(Object.keys(sums).filter((k) => !/^\d+$/.test(k))).toEqual([]);
      expect(sums).toEqual(fn(clean));
    });

  it("kernelSumsFar keeps a finite zmin", () => {
    expect(Number.isFinite(kernelSumsFar(dirty, 30, 0.5, 1).zmin)).toBe(true);
  });
});
