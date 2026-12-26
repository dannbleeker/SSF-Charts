import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";

/** A deck's own settings are read as they stand: a "colour" with 100,000 fields was walked once for every shape drawn in it. */
it("a style colour that is a huge object does not slow the drawing down", () => {
  const huge = Object.fromEntries(Array.from({ length: 200_000 }, (_, i) => [`k${i}`, 1]));
  const started = performance.now();
  const drawn = buildChart({ ...sampleConfig("stacked"), style: { text: huge, axis: huge } } as unknown as ChartConfig);
  expect(performance.now() - started).toBeLessThan(500);
  expect(drawn.nodes.length).toBe(buildChart(sampleConfig("stacked")).nodes.length);
});

it("CONTROL: a mark with a number that is none is still left out", () => {
  const cfg = sampleConfig("line");
  cfg.data.series[0].values[0] = 1e308 * 10;
  for (const n of buildChart(cfg).nodes) expect(JSON.stringify(n)).not.toContain("null");
});
