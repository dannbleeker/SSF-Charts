// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import type { ChartConfig } from "../src/core/types";
import { buildChart } from "../src/core/chart";
import { currentConfig, state, stateFromConfig } from "../src/taskpane/pane-state";
import { restoreOpeningMark, shiftIndexFields, undoStructureStep, indexFieldsOf } from "../src/taskpane/index-shift";
import { dataToSheet } from "../src/taskpane/sheet-model";
import { waterfallChain } from "../src/core/layout/waterfall";

/**
 * The opening-total bridge (`totalIndices: [0, 4]` with a value in the first column): the first column sums nothing,
 * so its value cannot be an "e" and the pane carries the mark beside the sheet. It used to keep the value and lose
 * the index, and the preview, Export and Update drew the grey opening bar as a blue increase.
 */
const bridge = (first: number | null): ChartConfig =>
  ({
    kind: "waterfall",
    waterfall: { totalIndices: [0, 4] },
    data: {
      categories: ["Open", "A", "B", "C", "Close"],
      series: [{ name: "EBITDA", values: [first, 10, -5, -8, null] }],
    },
  }) as unknown as ChartConfig;

const load = (cfg: ChartConfig) => Object.assign(state, stateFromConfig(cfg));
const totalsOf = () => currentConfig().waterfall?.totalIndices;

describe("a waterfall's opening total in the pane", () => {
  it("keeps index 0 from load to export, and the preview draws what the engine draws", () => {
    load(bridge(40));
    expect(totalsOf()).toEqual([0, 4]);
    expect(waterfallChain(currentConfig())[0].isTotal).toBe(true);
    expect(buildChart(currentConfig()).nodes.length).toBeGreaterThan(0);
  });

  it("keeps it while the value is edited, and idles while the cell is blank", () => {
    load(bridge(40));
    state.sheet.cells[1][1] = "55";
    expect(totalsOf()).toEqual([0, 4]);
    expect(currentConfig().data.series[0].values[0]).toBe(55);
    state.sheet.cells[1][1] = "";
    expect(totalsOf()).toEqual([4]);
    state.sheet.cells[1][1] = "e";
    expect(totalsOf()).toEqual([0, 4]);
  });

  it("marks nothing when the first column had no value to carry", () => {
    load(bridge(null));
    state.sheet.cells[1][1] = "7";
    // the 'e' the pane seeds for an empty first total is the sheet's own cell, so it was never carried beside it
    expect(state.extras.waterfall?.totalIndices).toBeUndefined();
    load({ ...bridge(40), waterfall: { totalIndices: [4] } } as ChartConfig);
    expect(totalsOf()).toEqual([4]);
  });

  it("moves with its column, is idle while another is drawn before it, and goes with it", () => {
    load(bridge(40));
    shiftIndexFields({ kind: "category-insert", index: 0 });
    state.sheet = dataToSheet({
      categories: ["N", "Open", "A", "B", "C", "Close"],
      series: [{ name: "EBITDA", values: [null, 40, 10, -5, -8, null] }],
    });
    expect(totalsOf()).toEqual([1]);
    state.sheet.cells[1][1] = "7";
    expect(totalsOf()).toEqual([]);

    load(bridge(40));
    shiftIndexFields({ kind: "category-remove", index: 0 });
    state.sheet = dataToSheet({
      categories: ["A", "B", "C", "Close"],
      series: [{ name: "EBITDA", values: [10, -5, -8, null] }],
    });
    expect(totalsOf()).toEqual([]);

    load(bridge(40));
    shiftIndexFields({ kind: "category-insert", index: 2 });
    expect(state.extras.waterfall?.totalIndices).toEqual([0]);
  });

  it("goes on a transpose and on a paste over the first category, and comes back with the undo", () => {
    for (const kind of ["reset", "replace"]) {
      load(bridge(40));
      const pre = indexFieldsOf(state);
      shiftIndexFields({ kind });
      expect(state.extras.waterfall?.totalIndices).toBeUndefined();
      restoreOpeningMark(pre);
      expect(state.extras.waterfall?.totalIndices).toEqual([0]);
    }
  });

  it("comes back when a column insert or removal at the start is undone", () => {
    load(bridge(40));
    const pre = indexFieldsOf(state);
    const change = { kind: "category-remove", index: 0 };
    shiftIndexFields(change);
    const post = indexFieldsOf(state);
    expect(post.totalIndices).toBeUndefined();
    undoStructureStep([change], pre, post);
    expect(state.extras.waterfall?.totalIndices).toEqual([0]);
  });

  it.each([null, 0])("keeps an opening total after a first column of %j, and draws the same bridge", (first) => {
    const cfg = {
      kind: "waterfall",
      waterfall: { totalIndices: [1, 4] },
      data: {
        categories: ["Pre", "Open", "Up", "Down", "End"],
        series: [{ name: "S", values: [first, 100, 50, -20, 0] }],
      },
    } as unknown as ChartConfig;
    const levels = (c: ChartConfig) => waterfallChain(c).map((b) => b.level);
    expect(levels(cfg)).toEqual([0, 100, 150, 130, 130]);
    load(cfg);
    expect(totalsOf()).toEqual([1, 4]);
    expect(levels(currentConfig())).toEqual([0, 100, 150, 130, 130]);
  });

  it("survives a kind switch and back, and a JSON round trip", () => {
    load(bridge(40));
    const there = { ...currentConfig(), kind: "stacked" } as ChartConfig;
    load(there);
    expect(currentConfig().waterfall?.totalIndices).toEqual([0, 4]);
    load({ ...currentConfig(), kind: "waterfall" } as ChartConfig);
    expect(totalsOf()).toEqual([0, 4]);
    load(JSON.parse(JSON.stringify(currentConfig())) as ChartConfig);
    expect(totalsOf()).toEqual([0, 4]);
  });

  it("moves a combo's bridge columns with the sheet, which the pane does not rebuild", () => {
    load({
      kind: "combo",
      combo: { columns: "waterfall" },
      waterfall: { totalIndices: [0, 4] },
      data: { categories: ["a", "b", "c", "d", "e"], series: [{ name: "S", values: [1, 2, 3, 4, 5] }] },
    } as unknown as ChartConfig);
    shiftIndexFields({ kind: "category-insert", index: 2 });
    expect(state.extras.waterfall?.totalIndices).toEqual([0, 5]);
  });
});
