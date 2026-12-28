// @vitest-environment jsdom
import { expect, it } from "vitest";
import type { ChartConfig } from "../src/core/types";
import { shiftIndexFields } from "../src/taskpane/index-shift";
import { currentConfig, state, stateFromConfig, valueLinesOf } from "../src/taskpane/pane-state";

/**
 * The engine reads "2", 1.6 and a band from 3 to 1; the pane moved whole numbers only, so after a new column a callout stood on the
 * wrong one, a band written backwards was dropped, and an arrow with `series: null` was taken for one whose series was removed.
 */
const data = {
  categories: ["A", "B", "C", "D"],
  series: [
    { name: "S", values: [1, 2, 3, 4] },
    { name: "T", values: [4, 3, 2, 1] },
  ],
};
const load = (cfg: object) => Object.assign(state, stateFromConfig({ kind: "clustered", data, ...cfg } as ChartConfig));

it("every spelling of a category follows its column", () => {
  load({
    decorations: {
      callouts: [
        { text: "x", category: "2", series: "1" },
        { text: "y", category: 1.6 },
      ],
      cagr: { from: "0", to: "3" },
      difference: { from: 0.4, to: 2.6 },
      bands: [{ axis: "x", from: 3, to: 1 }],
      forecastFrom: "2",
    },
    pie: { breakout: ["2"], explode: 3 },
  });
  shiftIndexFields({ kind: "category-insert", index: 1 });
  const { decorations: d, pie } = currentConfig();
  expect(d?.callouts?.map((c) => c.category)).toEqual([3, 3]);
  expect(d?.callouts?.[0].series).toBe(1);
  expect(d?.cagr).toMatchObject({ from: 0, to: 4 });
  expect(d?.difference).toMatchObject({ from: 0, to: 4 });
  expect(d?.bands).toEqual([{ axis: "x", from: 2, to: 4 }]);
  expect(d?.forecastFrom).toBe(3);
  expect(pie).toMatchObject({ breakout: [3], explode: [4] });
});

it("an arrow with no series stays when a series row is added or removed", () => {
  const arrow = { from: 0, to: 3, series: null };
  load({ decorations: { cagr: arrow, difference: arrow, callouts: [{ text: "x", category: 1, series: null }] } });
  shiftIndexFields({ kind: "series-insert", index: 1 });
  shiftIndexFields({ kind: "series-remove", index: 1 });
  const d = currentConfig().decorations;
  expect(d?.cagr).toEqual({ from: 0, to: 3 });
  expect(d?.difference).toEqual({ from: 0, to: 3 });
  expect(d?.callouts).toEqual([{ text: "x", category: 1 }]);
});

it("a waterfall's totals and groups written as text are read", () => {
  load({
    kind: "waterfall",
    waterfall: { totalIndices: ["3"], spacerIndices: 1, detailGroups: { of: "0", indices: ["2"] } },
  });
  expect(state.sheet.cells[1][4]).toBe("e");
  shiftIndexFields({ kind: "category-insert", index: 1 });
  expect(state.extras.waterfall).toMatchObject({ spacerIndices: [2], detailGroups: [{ of: 0, indices: [3] }] });
});

it("a difference arrow's value line written as text is the line the engine measures from", () => {
  load({
    decorations: { valueLines: [{ value: 15 }, { value: 25 }], difference: { from: 1, to: 3, fromValueLine: "1" } },
  });
  expect(currentConfig().decorations?.difference).toMatchObject({ fromValueLine: 1 });
});

it.each(["x", "X", " x "])("a band over the categories spelled %j follows its columns", (axis) => {
  load({ decorations: { bands: [{ axis, from: "3", to: 1 }] } });
  shiftIndexFields({ kind: "category-insert", index: 0 });
  expect(currentConfig().decorations?.bands).toEqual([{ axis: "x", from: 2, to: 4 }]);
});

it.each<[object, object]>([
  [{ value: 25 }, { mode: "value", value: 25 }],
  [
    { mode: "Value", value: "25" },
    { mode: "value", value: 25 },
  ],
  [{ mode: "Mean" }, { mode: "mean" }],
  [{ mode: "average" }, { mode: "mean" }],
])("the pane has a value line written %j as the engine draws it", (written, line) => {
  load({ decorations: { valueLines: [written] } });
  expect(valueLinesOf(state.decorations)).toEqual([line]);
  load({ decorations: { valueLine: written } });
  expect(valueLinesOf(state.decorations)).toEqual([line]);
});
