// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { valueExtent } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { currentConfig, state, stateFromConfig } from "../src/taskpane/pane-state";
import { rescaleCharts } from "../src/taskpane/same-scale";

const chart = (values: number[], scale?: ChartConfig["scale"]): ChartConfig => ({
  kind: "line",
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
/** What the slide stores: the tag is JSON, so the scale goes through a round trip. */
const stored = (s: ChartConfig["scale"]) => JSON.parse(JSON.stringify(s)) as ChartConfig["scale"];

describe("Same scale tells its own minimum from one the user set", () => {
  it("a minimum Same scale wrote is automatic again on the next run, once the data no longer needs it", () => {
    const first = scalesAfter([chart([10, 20]), chart([-5, 120])]);
    expect(first[0]?.min).toBe(-50);
    const [a, b] = scalesAfter([chart([10, 20], stored(first[0])), chart([5, 120], stored(first[1]))]);
    expect(a?.min, "stale Same-scale minimum kept as if the user set it").toBeUndefined();
    expect(b?.min).toBeUndefined();
  });
  it("a minimum the user set still wins, and is kept as theirs", () => {
    const [a, b] = scalesAfter([chart([10, 20], { min: -5 }), chart([1, 2])]);
    expect(a?.min).toBe(-5);
    expect(b?.min).toBe(-5);
    const [c, d] = scalesAfter([chart([10, 20], stored(a)), chart([1, 2], stored(b))]);
    expect(c?.min, "a set minimum that went through Same scale stays the user's").toBe(-5);
    expect(d?.min).toBe(-5);
  });
  it("the pane keeps the note across its own save while the minimum is untouched, and drops it when typed over", () => {
    const first = scalesAfter([chart([10, 20]), chart([-5, 120])]);
    Object.assign(state, stateFromConfig(chart([10, 20], stored(first[0]))));
    expect(currentConfig().scale?.min).toBe(-50);
    expect(rescaleCharts(parsed([currentConfig(), chart([5, 120])])).rescaled[0].cfg.scale?.min).toBeUndefined();
    state.scaleMin = "-50";
    state.scaleMin = "-7";
    expect((currentConfig().scale as { autoMin?: number }).autoMin).toBeUndefined();
  });
});

it("a minimum another chart set is not taken for the user's own on the charts it was given to", () => {
  const [a, b] = scalesAfter([chart([60, 70], { min: -20 }), chart([80, 90])]);
  expect([a, b].map((s) => s?.min)).toEqual([-20, -20]);
  const cleared = { ...stored(a), min: undefined };
  const next = scalesAfter([chart([60, 70], cleared), chart([80, 90], stored(b))]);
  expect(next.map((s) => s?.min)).toEqual([undefined, undefined]);
});
