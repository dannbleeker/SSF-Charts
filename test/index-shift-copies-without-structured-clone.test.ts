// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { dataToSheet } from "../src/taskpane/sheet-model";
import { indexFieldsOf, undoStructureStep } from "../src/taskpane/index-shift";
import { state } from "../src/taskpane/pane-state";

/** `structuredClone` is missing from Safari 15.0 to 15.3, and the undo snapshot used it on every edit. */
afterEach(() => vi.unstubAllGlobals());

describe("the undo snapshot of the index fields", () => {
  it("is made and applied where structuredClone does not exist", () => {
    vi.stubGlobal("structuredClone", undefined);
    state.kind = "scatter";
    state.sheet = dataToSheet({ categories: ["A", "B"], series: [{ name: "X", values: [1, 2] }] });
    state.extras.labelOffsets = { "label-1": { dx: 3, dy: 4 } } as never;
    const pre = indexFieldsOf(state);
    expect(pre.labelOffsets).toEqual({ "label-1": { dx: 3, dy: 4 } });
    expect(pre.labelOffsets, "a copy, not the live object").not.toBe(state.extras.labelOffsets);
    (state.extras.labelOffsets as Record<string, unknown>)["label-0"] = { dx: 1, dy: 1 };
    undoStructureStep([{ kind: "category-remove", index: 5 }], pre, indexFieldsOf(state));
    expect(Object.keys(state.extras.labelOffsets as object)).toEqual(["label-1"]);
  });
});
