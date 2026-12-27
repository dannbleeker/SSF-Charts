import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

const gantt = (series: [string, (number | null)[]][], workdays = false) =>
  ({
    kind: "gantt",
    width: 640,
    height: 300,
    data: { dates: true, categories: ["a", "b"], series: series.map(([name, values]) => ({ name, values })) },
    gantt: { workdays },
  }) as unknown as ChartConfig;

/** Days apart, but so large that adding one day changes nothing: the walk over the days never ended, and the pane froze. */
it.each([
  [gantt([["Milestone", [1.7e18, null]]])],
  [
    gantt([
      ["Start", [1e16, 1e16]],
      ["End", [1e16, 1e16]],
    ]),
  ],
  [
    gantt(
      [
        ["Start", [9.1e15, 9.1e15]],
        ["End", [9.1e15 + 4, 9.1e15 + 8]],
      ],
      true,
    ),
  ],
])("a gantt whose dates are no dates is drawn, case %#", (cfg) => {
  expect(buildChart(cfg).nodes.length).toBeGreaterThan(3);
});
