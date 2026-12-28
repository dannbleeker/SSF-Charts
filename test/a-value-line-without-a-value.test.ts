import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { stateFromConfig, valueLinesOf } from "../src/taskpane/pane-state";
import type { ChartConfig } from "../src/core/types";

/** The engine left such a line out and the pane kept it: its box read "undefined", and an arrow from line 0 named another one. */
it("is a line neither to the pane nor to the drawing", () => {
  const cfg = {
    kind: "stacked",
    width: 480,
    height: 300,
    data: { categories: ["A", "B"], series: [{ name: "S", values: [4, 8] }] },
    decorations: {
      valueLines: [
        { mode: "value" },
        { mode: "value", value: null },
        { mode: "value", value: "6" },
        { mode: "average" },
      ],
    },
  } as unknown as ChartConfig;
  const kept = [{ mode: "value", value: 6 }, { mode: "mean" }];
  expect(valueLinesOf(stateFromConfig(cfg).decorations)).toEqual(kept);
  const lines = (c: ChartConfig) => buildChart(c).nodes.filter((n) => /^value-line/.test(n.name ?? ""));
  expect(lines(cfg)).toEqual(lines({ ...cfg, decorations: { valueLines: kept } as ChartConfig["decorations"] }));
  const one = { ...cfg, decorations: { valueLine: { mode: "value" } } } as unknown as ChartConfig;
  expect(valueLinesOf(stateFromConfig(one).decorations)).toEqual([]);
});
