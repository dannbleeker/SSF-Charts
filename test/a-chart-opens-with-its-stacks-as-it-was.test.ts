// @vitest-environment jsdom
import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { rowsMissing } from "../src/core/named-rows";
import type { ChartConfig, ChartKind } from "../src/core/types";
import { currentConfig, state, stateFromConfig } from "../src/taskpane/pane-state";

/** The chart after it was opened in the pane and written back. */
function reopened(cfg: ChartConfig): ChartConfig {
  Object.assign(state, stateFromConfig(cfg), { editTarget: null });
  return currentConfig();
}

const drawn = (cfg: ChartConfig) => buildChart(cfg).nodes;

const base = (kind: ChartKind, stacks: (number | undefined)[]): ChartConfig => ({
  kind,
  width: 480,
  height: 300,
  data: {
    categories: ["2023", "2024"],
    series: [
      { name: "EU product", values: [30, 36], stack: stacks[0] },
      { name: "US product", values: [26, 90], stack: stacks[1] },
      { name: "EU services", values: [12, 16], stack: stacks[2] },
      { name: "US services", values: [9, 14], stack: stacks[3] },
    ],
  },
  decorations: { segmentLabels: true, legend: true } as ChartConfig["decorations"],
});

const NAMING: Record<string, Partial<ChartConfig>> = {
  plain: {},
  callout: { decorations: { callouts: [{ category: 1, series: 1, text: "US up" }] } },
  cagr: { decorations: { cagr: { from: 0, to: 1, series: 1 } } },
  difference: { decorations: { difference: { from: 0, to: 1, series: 2 } } } as Partial<ChartConfig>,
  variance: { decorations: { variance: { actual: 1, reference: 2 } } },
  nudge: { labelOffsets: { "label-1-1": { dx: 7, dy: -5 }, "total-0-s1": { dx: 3, dy: 3 } } },
  other: { otherBucket: { max: 2 }, labelOffsets: { "label-1-0": { dx: 30, dy: 0 } } },
  panels: { multiples: true as never },
  palette: { style: { palette: ["#aa0000", "#00aa00", "#0000aa"] } },
};

const ORDERS = [
  [0, 1, 0, 1],
  [1, 0, 1, 0],
  [1, 1, 0, 0],
  [undefined, 2, undefined, 1],
];
for (const stacks of ORDERS)
  it.each(Object.keys(NAMING))(`stacks ${stacks.map((s) => s ?? "-").join()}, %s: the same chart`, (what) => {
    const cfg = base("stacked", stacks);
    const more = NAMING[what];
    const full = { ...cfg, ...more, decorations: { ...cfg.decorations, ...more.decorations } } as ChartConfig;
    expect(drawn(reopened(full))).toEqual(drawn(full));
  });

it("with rows of no stack among them: targets, and the lines of a combo", () => {
  const target = base("stacked", [0, 1, 0, 1]);
  target.data.series.splice(1, 0, { name: "Target", values: [40, 60] });
  target.decorations = { ...target.decorations, callouts: [{ category: 1, series: 2, text: "US" }] };
  expect(drawn(reopened(target))).toEqual(drawn(target));
  const combo = base("combo", [0, 1, 0, 1]);
  combo.data.series.splice(2, 0, { name: "Rate", values: [40, 60], type: "line" });
  combo.labelOffsets = { "label-2-0": { dx: 9, dy: 0 } };
  expect(drawn(reopened(combo))).toEqual(drawn(combo));
});

it.each(["clustered", "stacked100", "heatmap", "mekko", "butterfly", "line", "area"] as ChartKind[])(
  "a %s chart, which reads no stacks, keeps its order",
  (kind) => {
    const cfg = base(kind, [0, 1, 0, 1]);
    const back = reopened(cfg);
    expect(back.data.series.map((s) => s.name)).toEqual(cfg.data.series.map((s) => s.name));
    expect(drawn(back)).toEqual(drawn(cfg));
  },
);

it("a 100% chart is one column whatever stacks its series carry", () => {
  const plain = base("stacked100", [undefined, undefined, undefined, undefined]);
  for (const stacks of [
    [0, 0, 1, 1],
    [0, 1, 0, 1],
  ])
    expect(drawn(base("stacked100", stacks))).toEqual(drawn(plain));
});

it("a name that is no text is blank, as the chart reads it", () => {
  for (const name of [{ toString: 1, valueOf: 1 }, ["Target"]]) {
    const cfg = base("stacked", [1, 0, 1, 0]);
    cfg.data.series[0].name = name as never;
    expect(drawn(reopened(cfg))).toEqual(drawn(cfg));
    expect(rowsMissing({ ...cfg, kind: "scatter" })).toEqual(["X", "Y"]);
  }
});

it("a combo with no line marked keeps its last series as the line", () => {
  const cfg = base("combo", [0, 1, undefined, undefined]);
  expect(drawn(reopened(cfg))).toEqual(drawn(cfg));
  const sorted: ChartConfig = { ...base("combo", [1, 0, 1, 0]), pareto: true };
  expect(drawn(reopened(sorted))).toEqual(drawn(sorted));
});

it("a row that is no column hides no blank row between the stacks above it", () => {
  const rows = () => state.sheet.cells.map((r) => r[0]);
  for (const last of [{ name: "Target" }, { name: "Error" }, { name: "Rate", type: "line" as const }]) {
    const cfg = base(last.type ? "combo" : "stacked", [0, 0, 1, 1]);
    cfg.data.series.push({ ...last, values: [40, 60] });
    expect(drawn(reopened(cfg))).toEqual(drawn(cfg));
    expect(rows()).toEqual(["", "EU product", "US product", "", "EU services", "US services", last.name]);
  }
});

it("a row added to a chart whose stacks are numbered from 1 opens no stack of its own", () => {
  reopened(base("stacked", [1, 2, 1, 2]));
  state.sheet.cells.push(["New", "5", "6"]);
  expect(currentConfig().data.series.map((s) => s.stack ?? 0)).toEqual([0, 1, 0, 1, 0]);
});

it("writes no colour of its own on a series, so a palette picked later colours them all", () => {
  expect(reopened(base("stacked", [0, 1, 0, 1])).data.series.map((s) => s.color)).toEqual(Array(4).fill(undefined));
});

it("a blank row put in the sheet is the person's word on the stacks", () => {
  const cfg = base("stacked", [0, 1, 0, 1]);
  reopened(cfg);
  expect(state.sheet.cells).toHaveLength(5);
  state.sheet.cells.splice(2, 0, ["", "", ""]);
  expect(currentConfig().data.series.map((s) => s.stack)).toEqual([0, 1, 1, 1]);
  // Under the last series it splits nothing: that series was cleared.
  reopened(cfg);
  state.sheet.cells[4] = ["", "", ""];
  expect(currentConfig().data.series.map((s) => s.stack)).toEqual([0, 1, 0]);
});

it.each(["line", "marker"] as const)(
  "a series marked %s on a chart that draws no lines is a column of its own stack",
  (type) => {
    const cfg = base("stacked", [1, undefined, 2, 2]);
    cfg.data.series[1].type = type;
    expect(drawn(reopened(cfg))).toEqual(drawn(cfg));
  },
);
