import { expect, it } from "vitest";
import { buildChart, normalizeConfig, valueExtent } from "../src/core/chart";
import { CHART_KINDS } from "../src/core/samples";
import { buildKpiTile, buildProcessFlow, buildTableScene } from "../src/core/elements";
import { estimateNodeCount } from "../src/core/node-estimate";
import type { ChartConfig } from "../src/core/types";

/**
 * A list where a series belongs was copied as an object, one field an entry: a deck could carry fifteen million zeros there, and
 * each build took eighteen seconds. The pane's own check refused it; a chart read from a deck does not pass that check.
 */
it("a list among the series is left out, at no cost, in every kind", () => {
  const series = { name: "S", values: [1, 2] };
  const cfg = (kind: string, rows: unknown[]) =>
    ({ kind, width: 400, height: 300, data: { categories: ["a", "b"], series: rows } }) as unknown as ChartConfig;
  const list = Array.from({ length: 300_000 }, () => 0);
  expect(normalizeConfig(cfg("stacked", [list, series])).data.series).toHaveLength(1);
  const began = performance.now();
  for (const { kind } of CHART_KINDS) {
    expect(JSON.stringify(buildChart(cfg(kind, [list, series]))), kind).toBe(
      JSON.stringify(buildChart(cfg(kind, [series]))),
    );
    valueExtent(cfg(kind, [list, series]));
  }
  // Copied, the list costs over half a second a build, and there are fifty here.
  expect(performance.now() - began).toBeLessThan(8000);
});

/** A tag that is a list and not a config was copied the same way before it was refused: Same scale waited thirty seconds for one. */
it("a list is no config either, and is refused before it is copied", () => {
  const list = Array.from({ length: 3_000_000 }, () => 0) as unknown as ChartConfig;
  const began = performance.now();
  for (const read of [normalizeConfig, buildChart, valueExtent]) expect(() => read(list)).toThrow(/no `data` object/);
  expect(performance.now() - began).toBeLessThan(1500);
});

it("nor is it copied by the estimate, which reads a chart before anything has judged it", () => {
  const list = Array.from({ length: 3_000_000 }, () => 0);
  const categories = Array.from({ length: 4096 }, (_, c) => `C${c}`);
  const rows = Array.from({ length: 11 }, (_, s) => ({ name: `S${s}`, values: [1, 2, 3] }));
  for (const { kind } of CHART_KINDS) {
    const cfg = { kind, data: { categories, series: [list, ...rows] } } as unknown as ChartConfig;
    const began = performance.now();
    expect(estimateNodeCount(cfg)).toBeGreaterThan(0);
    expect(performance.now() - began, kind).toBeLessThan(800);
  }
});

it("the texts of an element are held to the length a chart's are", () => {
  const long = "x".repeat(400_000);
  const began = performance.now();
  buildTableScene(Array.from({ length: 5 }, () => [long, long, long]));
  buildProcessFlow([long, long]);
  buildKpiTile({ label: long, value: long, delta: long });
  expect(performance.now() - began).toBeLessThan(1500);
});
