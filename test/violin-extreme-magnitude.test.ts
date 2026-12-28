import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { kernelSums, kernelSumsExact } from "../src/core/layout/violin";
import { sampleConfig } from "../src/core/samples";
import type { PolygonNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/**
 * The violin's density recurrence formed its first ratio as exp(-(step * (2 * z0 + step)) / (2 * h * h)):
 * h squared in DATA units. At 1e155 and above that is Infinity, below 1e-162 it is 0, the ratio became NaN,
 * every sum NaN, and the violin vanished without a word. The bandwidth's standard deviation had the same
 * flaw one line up (a sum of squared deviations is Infinity past ~1e154), which made h Infinity.
 * The arithmetic now runs in bandwidth units, so a chart does not change shape when its unit does.
 *
 * WHAT IS CLAIMED, AND WHAT IS NOT. `kernelSums` is proved at every magnitude below, 1e-300 included. A
 * CHART is drawn down to 1e-100 only: on the default axis the value axis collapses near 1e-102 and no
 * violin is drawn below it (as before round 36), which is why the chart loop filters `>= 1e-100`. Below
 * that a violin is drawn only on a pinned axis; `violin-magnitude-reach.test.ts` covers that, and is the
 * only route to the standard-deviation rescale for data below 1e-150.
 */
const MAGNITUDES = [1e-300, 1e-200, 1e-170, 1e-100, 1e-50, 1, 1e100, 1e150, 1e155, 1e200, 1e300];

const violinOf = (mag: number, cats = 3, perCat = 20): ChartConfig => {
  const base = sampleConfig("violin");
  const categories = Array.from({ length: cats }, (_, i) => "c" + i);
  const series = Array.from({ length: perCat }, (_, k) => ({
    name: "s" + k,
    values: categories.map((_, i) => (((k * 7 + i) % 13) + 1) * mag),
  }));
  // Without the axis, whose numbers take more of the width the longer they are.
  return {
    ...base,
    decorations: { ...base.decorations, valueAxis: false },
    data: { ...base.data, categories, series },
  } as ChartConfig;
};

const polygons = (cfg: ChartConfig): PolygonNode[] =>
  buildChart(cfg).nodes.filter((n): n is PolygonNode => n.kind === "polygon");

describe("a violin does not depend on the unit its data is in", () => {
  for (const mag of MAGNITUDES) {
    it(`kernelSums at ${mag} is finite and equals the direct sum`, () => {
      const samples = Array.from({ length: 20 }, (_, i) => (((i * 7) % 13) + 1) * mag);
      const lo = Math.min(...samples);
      const hi = Math.max(...samples);
      const h = (hi - lo) / 10;
      const gLo = lo - h;
      const step = (hi + h - gLo) / 40;
      const fast = kernelSums(samples, gLo, step, h);
      const exact = kernelSumsExact(samples, gLo, step, h);
      expect(fast.every(Number.isFinite)).toBe(true);
      for (let k = 0; k <= 40; k++) expect(Math.abs(fast[k] - exact[k]) / exact[k]).toBeLessThan(1e-9);
    });
  }

  for (const mag of MAGNITUDES.filter((m) => m >= 1e-100)) {
    it(`a chart at ${mag} still draws a finite body per category`, () => {
      const polys = polygons(violinOf(mag));
      expect(polys.length).toBe(3);
      for (const p of polys) for (const q of p.points) expect(Number.isFinite(q.x) && Number.isFinite(q.y)).toBe(true);
    });
  }

  it("draws the same shape at 1e200 as at 1 (the shape is scale-free)", () => {
    const a = polygons(violinOf(1));
    const b = polygons(violinOf(1e200));
    expect(b.length).toBe(a.length);
    for (let i = 0; i < a.length; i++) {
      expect(b[i].points.length).toBe(a[i].points.length);
      for (let j = 0; j < a[i].points.length; j++) {
        expect(b[i].points[j].x).toBeCloseTo(a[i].points[j].x, 4);
        expect(b[i].points[j].y).toBeCloseTo(a[i].points[j].y, 4);
      }
    }
  });
});
