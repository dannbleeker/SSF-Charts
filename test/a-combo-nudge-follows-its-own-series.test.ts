// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { shiftIndexFields } from "../src/taskpane/index-shift";
import { state } from "../src/taskpane/pane-state";
import { dataToSheet, removeRow } from "../src/taskpane/sheet-model";

/** A combo counts its columns and its lines apart, in whatever order the sheet holds them. */
function setup(types: (string | undefined)[], names: string[], offsets: Record<string, unknown>) {
  state.kind = "combo";
  state.sheet = dataToSheet({ categories: ["Q1", "Q2"], series: names.map((name) => ({ name, values: [1, 2] })) });
  state.seriesMeta = types.map((type) => (type ? ({ type } as never) : undefined));
  state.extras.labelOffsets = offsets as never;
  state.decorations = {} as never;
}
const after = (row: number) => {
  removeRow(state.sheet.cells, row, shiftIndexFields);
  return Object.keys(state.extras.labelOffsets as object).sort();
};

describe("a label nudge on a combo follows its column or its line through a row edit", () => {
  it.each([
    ["removing a line above the columns moves no column's nudge", 1, ["label-1-0"], ["label-1-0"]],
    ["removing a column moves the nudge of the column after it", 2, ["label-1-0"], ["label-0-0"]],
    ["a waterfall's segment label too", 2, ["label-0-s1"], ["label-0-s0"]],
  ])("%s", (_, row, before, then) => {
    // The second line keeps the columns columns: with no line marked, the engine takes the last series for one.
    setup(
      ["line", undefined, undefined, "line"],
      ["L", "X", "Y", "M"],
      Object.fromEntries(before.map((k) => [k, { dx: 1, dy: 1 }])),
    );
    expect(after(row)).toEqual(then);
  });
  it("removing a line drops its nudges and moves those of the next", () => {
    setup([undefined, "line", "line"], ["X", "A", "B"], {
      "combo-label-0-0": { dx: 1, dy: 1 },
      "combo-label-1-1": { dx: 2, dy: 2 },
      "combo-series-label-1": { dx: 3, dy: 3 },
    });
    expect(after(2)).toEqual(["combo-label-0-1", "combo-series-label-0"]);
  });
});
