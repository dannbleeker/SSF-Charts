// @vitest-environment jsdom
import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig, ChartKind } from "../src/core/types";
import { currentConfig, state, stateFromConfig } from "../src/taskpane/pane-state";

/** The chart after it was opened in the pane and written back. */
function reopened(cfg: ChartConfig): ChartConfig {
  Object.assign(state, stateFromConfig(cfg), { editTarget: null });
  return currentConfig();
}

/** What is drawn, without the names and the order: a legend lists the series as the sheet does. */
const drawn = (cfg: ChartConfig): string[] =>
  buildChart(cfg)
    .nodes.map((n) => {
      const rest: Record<string, unknown> = { ...n };
      delete rest.name;
      return JSON.stringify(rest, Object.keys(rest).sort());
    })
    .sort();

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
  decorations: { segmentLabels: true, legend: false, seriesLabels: false } as ChartConfig["decorations"],
});

const NAMING: Record<string, Partial<ChartConfig>> = {
  plain: {},
  callout: { decorations: { callouts: [{ category: 1, series: 1, text: "US up" }] } },
  cagr: { decorations: { cagr: { from: 0, to: 1, series: 1 } } },
  difference: { decorations: { difference: { from: 0, to: 1, series: 2 } } } as Partial<ChartConfig>,
  variance: { decorations: { variance: { actual: 1, reference: 2 } } },
  nudge: { labelOffsets: { "label-1-1": { dx: 7, dy: -5 }, "total-0-s1": { dx: 3, dy: 3 } } },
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

it("panels too, each of which is one series", () => {
  const cfg: ChartConfig = { ...base("stacked", [0, 1, 0, 1]), multiples: true as never };
  expect(drawn(reopened(cfg))).toEqual(drawn(cfg));
});

it("keeps a palette of its own for the colours written on moved series", () => {
  const cfg: ChartConfig = { ...base("stacked", [0, 1, 0, 1]), style: { palette: ["#aa0000", "#00aa00", "#0000aa"] } };
  expect(drawn(reopened(cfg))).toEqual(drawn(cfg));
});
