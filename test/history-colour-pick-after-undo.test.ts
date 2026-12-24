// @vitest-environment jsdom
import { beforeEach, describe, expect, it } from "vitest";
import { dataToSheet } from "../src/taskpane/sheet-model";
import { endColourPick, recordColourPick, redoStep, resetHistory, snapshot, undoStep } from "../src/taskpane/history";
import { state } from "../src/taskpane/pane-state";

/**
 * A native colour picker stays open while Ctrl+Z is pressed, and goes on firing `input`. Those events extend the pick's step only
 * while that step is the newest; after an undo the newest is the step the undo restored, and overwriting it lost that step.
 */
const cellsOf = (snap: string): unknown[][] => JSON.parse(snap).cells;
const edit = (label: string) => {
  state.sheet = dataToSheet({ categories: [label], series: [{ name: "S", values: [1] }] });
  snapshot();
};

beforeEach(() => {
  endColourPick();
  state.seriesColors = [];
  state.sheet = dataToSheet({ categories: ["base"], series: [{ name: "S", values: [1] }] });
  resetHistory();
});

describe("a colour pick that goes on after Ctrl+Z", () => {
  it("is a step of its own and leaves the step the undo restored", () => {
    edit("one");
    state.seriesColors[0] = "#111111";
    recordColourPick(0);
    undoStep();
    state.seriesColors[0] = "#222222";
    recordColourPick(0); // the picker is still open and fires again
    const first = undoStep()!;
    expect(
      JSON.parse(first.snap).seriesColors,
      "undoing the second pick lands on the edit before the first",
    ).not.toEqual(["#222222"]);
    expect(JSON.stringify(cellsOf(first.snap)), "the cell edit step was overwritten by the pick").toContain("one");
    const second = undoStep()!;
    expect(JSON.stringify(cellsOf(second.snap))).toContain("base");
  });

  it("does not extend a pick across Ctrl+Y either", () => {
    edit("one");
    state.seriesColors[0] = "#111111";
    recordColourPick(0);
    undoStep();
    redoStep();
    state.seriesColors[0] = "#333333";
    recordColourPick(0);
    expect(JSON.parse(undoStep()!.snap).seriesColors).toEqual(["#111111"]);
  });
});
