import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";

/**
 * A BUBBLE CHART OF ALL-POSITIVE DATA HAS NO NEGATIVE AXIS (nit 15).
 *
 * The bubble padding (the room the biggest bubble needs so its centre can stand on its value) widened the domain by data units
 * BEFORE the nice ticks were chosen: data from 0 to 100 became -15 to 115 and its ticks -50 to 150. Now the ticks stop at
 * zero when only the padding crosses it, and the plot still maps the padded range, so a bubble on an edge value stands exactly on
 * it. The 123 showcase charts, the charts of examples/charts.json and a sample per kind (150 scenes) build to the same scene as
 * before: none of them has a bubble within a radius of zero.
 */
type Cfg = Parameters<typeof buildChart>[0];
const bubble = (x: number[], y: number[], size: number[]): Cfg => ({
  ...(sampleConfig("bubble") as Cfg),
  data: {
    categories: x.map((_, i) => `P${i + 1}`),
    series: [
      { name: "X", values: x },
      { name: "Y", values: y },
      { name: "Size", values: size },
    ],
  },
});
const ticks = (cfg: Cfg, axis: "x" | "y") =>
  buildChart(cfg)
    .nodes.filter((n) => n.kind === "text" && n.name === `${axis}-axis`)
    .map((n) => Number((n as { text: string }).text));
const centres = (cfg: Cfg) =>
  buildChart(cfg)
    .nodes.filter((n) => n.kind === "ellipse" && /^point-\d+$/.test(n.name ?? ""))
    .map((n) => n as unknown as { cx: number; cy: number; name: string });

describe("bubble axes", () => {
  const positive = bubble([0, 25, 60, 100], [10, 40, 70, 95], [5, 20, 10, 30]);

  it("all-positive data has no negative tick on either axis, and a nice, even step", () => {
    for (const axis of ["x", "y"] as const) {
      const t = ticks(positive, axis);
      expect(Math.min(...t), `${axis} ticks ${t}`).toBeGreaterThanOrEqual(0);
      const steps = new Set(t.slice(1).map((v, i) => v - t[i]));
      expect([...steps], `${axis} steps`).toHaveLength(1);
      expect(
        [1, 2, 5].includes(Number([...steps][0]) / 10 ** Math.floor(Math.log10([...steps][0]))),
        `${axis} step`,
      ).toBe(true);
    }
  });

  it("a bubble on the edge value still stands exactly on it (the padding is kept, only the labels stop at zero)", () => {
    // Drawn largest first, so found by name: point-N is the Nth row.
    const at = (i: number) => centres(positive).find((c) => c.name === `point-${i}`)!;
    const ys = [10, 40, 70, 95];
    // Linear in the value: the scale between the ends equals the scale between the middle two.
    expect((at(3).cx - at(0).cx) / 100).toBeCloseTo((at(2).cx - at(1).cx) / 35, 6);
    expect((at(0).cy - at(3).cy) / (ys[3] - ys[0])).toBeCloseTo((at(1).cy - at(2).cy) / (ys[2] - ys[1]), 6);
  });

  it("all-negative data has no positive tick", () => {
    const cfg = bubble([-100, -25, -60, -5], [-10, -40, -70, -95], [5, 20, 10, 30]);
    for (const axis of ["x", "y"] as const) expect(Math.max(...ticks(cfg, axis)), axis).toBeLessThanOrEqual(0);
  });

  it("CONTROL: data that crosses zero keeps its negative ticks", () => {
    const cfg = bubble([-50, 25, 60, 100], [-10, 40, 70, 95], [5, 20, 10, 30]);
    expect(Math.min(...ticks(cfg, "x"))).toBeLessThan(0);
    expect(Math.min(...ticks(cfg, "y"))).toBeLessThan(0);
  });

  it("CONTROL: positive data far from zero is untouched (the sample's own axes)", () => {
    expect(ticks(sampleConfig("bubble") as Cfg, "x")).toEqual([0, 20, 40, 60, 80]);
    expect(ticks(sampleConfig("bubble") as Cfg, "y")).toEqual([0, 20, 40, 60, 80]);
  });
});
