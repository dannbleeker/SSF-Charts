import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";
import { inkOf } from "./helpers/label-ink";

/** The number of a thin bar stood right of it only, and one at the right edge was left out with the row empty on its left. */
const bridge = (values: number[], totalIndices: number[]): ChartConfig => ({
  kind: "waterfall",
  width: 480,
  height: 300,
  data: { categories: values.map((_, i) => `C${i}`), series: [{ name: "S", values }] },
  waterfall: { totalIndices },
});
const CASES: [string, ChartConfig][] = [
  ["steps at the top of the axis", bridge([100, -2, 2, 0], [3])],
  ["the last step on a tick", bridge([98, 1, 1, 0], [3])],
  ["a maximum under the bars", { ...sampleConfig("waterfall"), scale: { max: 50 } }],
];

it.each(CASES)("%s", (_, cfg) => {
  const labels = (horizontal: boolean) =>
    buildChart({ ...cfg, horizontal }).nodes.filter((n) => n.kind === "text" && /^label-/.test(n.name ?? ""));
  const sideways = labels(true);
  expect(sideways.map((n) => n.name).sort()).toEqual(
    labels(false)
      .map((n) => n.name)
      .sort(),
  );
  for (const n of sideways) {
    if (n.kind !== "text") continue;
    const ink = inkOf(n);
    expect(ink.x0, n.name).toBeGreaterThanOrEqual(0);
    expect(ink.x1, n.name).toBeLessThanOrEqual(cfg.width);
  }
});
