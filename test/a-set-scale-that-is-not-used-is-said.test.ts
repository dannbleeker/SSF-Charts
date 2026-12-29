// @vitest-environment jsdom
import { afterAll, describe, expect, it } from "vitest";
import { buildChart, SCALE_KINDS, scaleUnused } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, importConfig, sleep } from "./helpers/pane-boot";

/** A minimum over all data was dropped without a word, with the box still holding it. */
afterAll(async () => {
  await sleep(250);
});

const NOT_USED: { min?: number; max?: number }[] = [{ min: 1e6 }, { max: -1e6 }];

describe("a set end of the axis that the chart does not use", () => {
  it.each(SCALE_KINDS)("%s: is known as unused exactly where the chart is drawn without it", (kind) => {
    const cfg = { ...sampleConfig(kind), scale: undefined };
    const own = JSON.stringify(buildChart(cfg).nodes);
    for (const scale of [...NOT_USED, { min: 1 }, { max: 1e6 }, { min: -1e6, max: 1e6 }]) {
      const unused = scaleUnused({ ...cfg, scale });
      expect(unused, JSON.stringify(scale)).toBe(NOT_USED.includes(scale));
      if (unused) expect(JSON.stringify(buildChart({ ...cfg, scale }).nodes)).toBe(own);
    }
    expect(scaleUnused(cfg)).toBe(false);
  });

  it("a combo whose lines have an axis of their own", () => {
    const cfg: ChartConfig = { ...sampleConfig("combo"), combo: { secondaryAxis: true } } as ChartConfig;
    expect(scaleUnused({ ...cfg, scale: { min: 1e6 } })).toBe(true);
  });

  it.each<[string, Partial<ChartConfig>]>([
    ["a Pareto, which is drawn as a combo", { kind: "clustered", pareto: true, scale: { min: 100 } }],
    ["a minimum equal to the maximum", { kind: "clustered", scale: { min: 20, max: 20 } }],
    ["zero or less on a logarithmic axis", { kind: "clustered", logScale: true, scale: { min: -5 } }],
  ])("%s", (_, more) => {
    const data = { categories: ["a", "b", "c"], series: [{ name: "x", values: [10, 40, 30] }] };
    const cfg = { width: 480, height: 300, data, ...more } as ChartConfig;
    expect(scaleUnused(cfg)).toBe(true);
    expect(buildChart(cfg).nodes).toEqual(buildChart({ ...cfg, scale: undefined }).nodes);
  });

  it("the pane says so under the preview, and stops when it is used", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const hint = () => $("unmatched-regions-hint");
    await importConfig({ ...sampleConfig("stacked"), scale: { min: 100000 } });
    expect(hint().hidden).toBe(false);
    expect(hint().textContent).toContain("axis scale you set is not used");
    await importConfig({ ...sampleConfig("stacked"), scale: { max: 100000 } });
    expect(hint().hidden).toBe(true);
  });
});
