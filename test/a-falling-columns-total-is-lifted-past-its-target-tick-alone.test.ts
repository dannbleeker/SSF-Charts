import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

const total = (cfg: ChartConfig) => {
  const t = buildChart(cfg).nodes.find((n) => n.name === "total-1");
  if (t?.kind !== "text") throw new Error("no total");
  return { x: t.x, y: t.y };
};

it.each([false, true])("keeps a falling column's total by its own zero, horizontal %s", (horizontal) => {
  const cfg = (withError: boolean): ChartConfig => ({
    kind: "stacked",
    horizontal,
    width: 360,
    height: 240,
    data: {
      categories: ["A", "B", "C"],
      series: [
        { name: "Result", values: [400, -661, 700] },
        ...(withError ? [{ name: "Error", values: [60, 80, 60] }] : []),
        { name: "Target", values: [300, 50, 600] },
      ],
    },
    decorations: { segmentLabels: true, totals: true },
  });
  // A whisker at the far end of the bar is nothing to step round: the total stands where it does without one.
  const [withWhisker, without] = [total(cfg(true)), total(cfg(false))];
  expect(Math.abs(withWhisker.x - without.x)).toBeLessThan(12);
  expect(Math.abs(withWhisker.y - without.y)).toBeLessThan(12);
});
