// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { dataToSheet } from "../src/taskpane/sheet-model";
import { indexFieldsOf, redoStructureStep, shiftIndexFields, undoStructureStep } from "../src/taskpane/index-shift";
import { state } from "../src/taskpane/pane-state";
import type { ChartData } from "../src/core/types";

const data = (): ChartData => ({
  categories: ["A", "B", "C", "D"],
  series: [
    { name: "X", values: [1, 2, 3, 4] },
    { name: "Y", values: [1, 2, 3, 4] },
  ],
});

/** The grid after column `index` is removed. */
function removeColumn(d: ChartData, index: number): void {
  d.categories.splice(index, 1);
  d.series.forEach((s) => s.values.splice(index, 1));
}
const keys = () => Object.keys(state.extras.labelOffsets as object).sort();

describe("scatter point nudges through remove -> touch -> undo", () => {
  it("a nudge on a point behind a removed point returns to the same point after undo", () => {
    state.kind = "scatter";
    state.sheet = dataToSheet(data());
    state.extras.labelOffsets = { "label-3": { dx: 7, dy: 7 } } as never; // point D
    const pre = indexFieldsOf(state);
    const change = { kind: "category-remove", index: 1 }; // remove column B
    shiftIndexFields(change);
    const post = indexFieldsOf(state);
    expect(keys()).toEqual(["label-2"]); // D is now the third point
    const after = data();
    removeColumn(after, 1);
    state.sheet = dataToSheet(after);
    // The user nudges another label before pressing Ctrl+Z.
    (state.extras.labelOffsets as Record<string, unknown>)["label-0"] = { dx: 1, dy: 1 };
    undoStructureStep([change], pre, post);
    expect(keys()).toEqual(["label-0", "label-3"]);
  });

  it("a nudge made BEHIND the removed point since the removal follows its point back", () => {
    state.kind = "scatter";
    state.sheet = dataToSheet(data());
    state.extras.labelOffsets = {} as never;
    const pre = indexFieldsOf(state);
    const change = { kind: "category-remove", index: 1 };
    shiftIndexFields(change);
    const post = indexFieldsOf(state);
    const after = data();
    removeColumn(after, 1);
    state.sheet = dataToSheet(after);
    (state.extras.labelOffsets as Record<string, unknown>)["label-2"] = { dx: 2, dy: 2 }; // D, third of A C D
    undoStructureStep([change], pre, post);
    expect(keys()).toEqual(["label-3"]); // D is the fourth of A B C D again
  });

  it("a column with no point does not renumber anything when it comes back", () => {
    state.kind = "scatter";
    const d = data();
    d.series[0].values[1] = null; // B has no X, so it is not a point
    state.sheet = dataToSheet(d);
    state.extras.labelOffsets = {} as never;
    const pre = indexFieldsOf(state);
    const change = { kind: "category-remove", index: 1 };
    shiftIndexFields(change);
    const post = indexFieldsOf(state);
    const after = data();
    after.series[0].values[1] = null;
    removeColumn(after, 1);
    state.sheet = dataToSheet(after);
    (state.extras.labelOffsets as Record<string, unknown>)["label-2"] = { dx: 2, dy: 2 }; // D, third of A C D
    undoStructureStep([change], pre, post);
    expect(keys()).toEqual(["label-2"]);
  });

  it("undo of a remove with no other change restores exactly, and redo removes it again", () => {
    state.kind = "scatter";
    state.sheet = dataToSheet(data());
    state.extras.labelOffsets = { "label-3": { dx: 7, dy: 7 } } as never;
    const pre = indexFieldsOf(state);
    const change = { kind: "category-remove", index: 1 };
    shiftIndexFields(change);
    const post = indexFieldsOf(state);
    const after = data();
    removeColumn(after, 1);
    state.sheet = dataToSheet(after);
    undoStructureStep([change], pre, post);
    expect(keys()).toEqual(["label-3"]);
    state.sheet = dataToSheet(data());
    redoStructureStep([change]);
    expect(keys()).toEqual(["label-2"]);
  });
});
