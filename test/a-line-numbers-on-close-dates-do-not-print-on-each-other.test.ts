import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

it.each([
  [
    ["2024-03-01", "2024-03-03", "2024-06-01", "2024-12-01"],
    [1250, 1310, 1600, 1900],
  ],
  [
    ["2024-03-01", "2024-03-02", "2024-03-03", "2024-06-01", "2024-12-01"],
    [1250, 1310, 1290, 1600, 1900],
  ],
])("stacks the numbers of close dates %s instead of printing them on each other", (categories, values) => {
  const cfg: ChartConfig = {
    kind: "line",
    width: 480,
    height: 300,
    data: { categories, series: [{ name: "Sales", values }] },
  };
  const boxes = buildChart(cfg).nodes.flatMap((n) => (n.kind === "text" && n.name?.startsWith("label-") ? [n] : []));
  expect(boxes).toHaveLength(values.length);
  for (const [i, a] of boxes.entries())
    for (const b of boxes.slice(i + 1)) {
      const sameColumn = Math.abs(a.x - b.x) < 30;
      if (sameColumn) expect(Math.abs(a.y - b.y)).toBeGreaterThanOrEqual(a.fontSize);
    }
});
