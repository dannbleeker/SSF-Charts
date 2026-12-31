// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { valueExtent } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { rescaleCharts } from "../src/taskpane/same-scale";

const chart = (values: number[], scale?: ChartConfig["scale"], kind: ChartConfig["kind"] = "line"): ChartConfig => ({
  kind,
  width: 480,
  height: 320,
  scale,
  data: { categories: values.map((_, i) => `C${i}`), series: [{ name: "S", values }] },
});
const parsed = (cfgs: ChartConfig[]) =>
  cfgs.map((cfg, i) => ({
    target: { slideId: `s${i}`, shapeId: `a${i}`, left: 0, top: 0 },
    cfg,
    extent: valueExtent(cfg)!,
  }));
const scalesAfter = (cfgs: ChartConfig[]) => rescaleCharts(parsed(cfgs)).rescaled.map((r) => r.cfg.scale);

/**
 * Same scale pins every chart to the union of the charts' extents. It wrote `min: undefined` over a
 * chart's own axis minimum unless the union went below zero, so a truncated axis (min 50) a user had
 * set on purpose silently went back to automatic.
 */
describe("Same scale and a minimum the user set", () => {
  it("keeps it when it is the lowest bound among the charts", () => {
    const [a, b] = scalesAfter([chart([60, 80, 90], { min: 50 }), chart([70, 120, 95], { min: 50 })]);
    expect(a?.min).toBe(50);
    expect(b?.min).toBe(50);
    expect(a?.max).toBe(b?.max);
  });
  it("keeps the lowest of several set minimums, on every chart", () => {
    const [a, b] = scalesAfter([chart([60, 80], { min: 50 }), chart([70, 120], { min: 40 })]);
    expect([a?.min, b?.min]).toEqual([40, 40]);
  });
  it("keeps the lower set minimum on a second press, on a line and on a log scale", () => {
    const again = (cfgs: ChartConfig[]) => {
      const first = rescaleCharts(parsed(cfgs)).rescaled.map((r) => r.cfg);
      return scalesAfter(structuredClone(first)).map((s) => s?.min);
    };
    expect(again([chart([60, 80, 90], { min: 50 }), chart([70, 120, 95], { min: 40 })])).toEqual([40, 40]);
    const log = (values: number[], min: number) => ({ ...chart(values, { min }), logScale: true });
    expect(again([log([200, 500], 100), log([300, 900], 10)])).toEqual([10, 10]);
  });
  it("does not keep a minimum over zero as yours when another chart's set one takes the axis below zero", () => {
    const cfgs = [chart([30, -40, 50], { min: -100 }, "clustered"), chart([300, 800], { min: 10 }, "clustered")];
    const [, b] = rescaleCharts(parsed(cfgs)).rescaled.map((r) => r.cfg);
    const [again] = scalesAfter([structuredClone(b), chart([300, 400], undefined, "clustered")]);
    expect(again?.min).toBeUndefined();
  });
  it("gives both charts the same axis on the first press where one's set minimum is over its negative numbers", () => {
    const cfgs = [chart([30, -40, 50], { min: 20 }, "clustered"), chart([300, 800, 500], undefined, "clustered")];
    const [a, b] = scalesAfter(cfgs);
    expect(a?.min).toBe(b?.min);
    expect(a?.min).toBeLessThanOrEqual(-40);
  });
  it("shows a chart's negative numbers under its set zero on the first press where another takes the axis below zero", () => {
    const cfgs = [chart([900, -20, 120], { min: 0 }), chart([60, 80, 300], { min: -10 })];
    const first = scalesAfter(cfgs);
    expect(first[0]!.min).toBeLessThanOrEqual(-20);
    expect(scalesAfter(cfgs).map((s) => s?.min)).toEqual(first.map((s) => s?.min));
  });

  it("keeps a negative minimum the data does not reach", () => {
    const [a] = scalesAfter([chart([10, 20], { min: -30 }), chart([5, 8])]);
    expect(a?.min).toBe(-30);
  });
  it("lets a lower automatic bound win: a shared axis cannot start at 50 for one chart and lower for another", () => {
    const [a, b] = scalesAfter([chart([60, 80], { min: 50 }), chart([5, 120])]);
    expect(a?.min).toBeUndefined();
    expect(b?.min).toBeUndefined();
  });
  it("takes none that its own chart is drawn without, with all data under it", () => {
    const fresh = scalesAfter([chart([10, 20], undefined, "clustered"), chart([30, 40], undefined, "clustered")]);
    const stale = scalesAfter([chart([10, 20], { min: 500 }, "clustered"), chart([30, 40], { min: 500 }, "clustered")]);
    expect(stale).toEqual(fresh);
    // And a deck it had been written into is healed.
    const wrote = { min: 500, max: 600, autoMax: 600 } as ChartConfig["scale"];
    expect(scalesAfter([chart([10, 20], wrote, "clustered"), chart([30, 40], wrote, "clustered")])).toEqual(fresh);
  });
  it("reads the ends as the chart does: in order, and a number written as text", () => {
    const max = (scale: unknown) =>
      scalesAfter([
        chart([10, 40], scale as ChartConfig["scale"], "clustered"),
        chart([20, 90], undefined, "clustered"),
      ])[0]?.max;
    expect(max({ min: 120, max: 0 })).toBe(120);
    expect(max({ max: "200" })).toBe(200);
  });
  it("is the round number under the data for charts that set nothing, as on a chart of its own", () => {
    const [a, b] = scalesAfter([chart([10, 20]), chart([-5, 120])]);
    expect(a?.min).toBe(-50);
    expect(b?.min).toBe(-50);
  });
});

describe("Same scale pressed twice", () => {
  it("gives the same scale the second time, where a set zero stood only for the maximum beside it", () => {
    const cfgs = [chart([-20, -30], { min: 0, max: 50 }, "clustered"), chart([60, 80], undefined, "clustered")];
    const first = rescaleCharts(parsed(cfgs)).rescaled.map((r) => r.cfg);
    const again = scalesAfter(structuredClone(first));
    expect(again.map((s) => [s?.min, s?.max])).toEqual(first.map((c) => [c.scale?.min, c.scale?.max]));
  });
});
