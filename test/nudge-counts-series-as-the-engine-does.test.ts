// @vitest-environment jsdom
import { beforeEach, describe, expect, it } from "vitest";
import { carriedRowRoles } from "../src/core/chart";
import { indexFieldsOf, shiftIndexFields, undoStructureStep, type StructureChange } from "../src/taskpane/index-shift";
import { state } from "../src/taskpane/pane-state";
import { dataToSheet, insertSeriesRow, removeRow } from "../src/taskpane/sheet-model";
import type { ChartKind } from "../src/core/types";

const rows = (names: string[]) => ({
  categories: ["Q1", "Q2"],
  series: names.map((name) => ({ name, values: [1, 2] })),
});
function setup(kind: ChartKind, names: string[], offsets: Record<string, unknown>) {
  state.kind = kind;
  state.sheet = dataToSheet(rows(names));
  state.extras.labelOffsets = offsets as never;
  state.decorations = {} as never;
}
const nudges = () => Object.keys(state.extras.labelOffsets as object).sort();
const edit = (fn: (report: (c: StructureChange) => void) => unknown) => {
  const changes: StructureChange[] = [];
  const pre = indexFieldsOf(state);
  fn((c) => {
    changes.push(c);
    shiftIndexFields(c);
  });
  return { changes, pre, post: indexFieldsOf(state) };
};

describe("a label nudge follows its series when an Error, Target or Band row stands above the data rows", () => {
  beforeEach(() => {
    state.kind = "clustered";
  });
  it("the engine's own rule says which rows it takes out", () => {
    expect(carriedRowRoles("clustered", ["Target", "A", "Error", "B"])).toEqual(["target", null, "error", null]);
    expect(carriedRowRoles("combo", ["Error", "A"])).toEqual([null, null]);
    expect(carriedRowRoles("line", ["Band low", "A", "Band high"])).toEqual(["band", null, "band"]);
    expect(carriedRowRoles("stacked", ["Band low", "A"])).toEqual([null, null]);
    expect(carriedRowRoles("waterfall", ["Target", "A"])).toEqual(["target", null]);
  });
  it("deleting the Target row above moves no nudge", () => {
    setup("clustered", ["Target", "A", "B"], { "label-1-0": { dx: 3, dy: 3 } }); // B
    edit((report) => removeRow(state.sheet.cells, 1, report));
    expect(nudges()).toEqual(["label-1-0"]);
  });
  it("deleting series A moves the nudge on B up to the first drawn series", () => {
    setup("clustered", ["Target", "A", "B"], { "label-1-0": { dx: 3, dy: 3 } });
    edit((report) => removeRow(state.sheet.cells, 2, report));
    expect(nudges()).toEqual(["label-0-0"]);
  });
  it("deleting B drops its nudge and keeps A's", () => {
    setup("clustered", ["Error", "A", "B"], { "label-1-0": { dx: 1, dy: 1 }, "label-0-1": { dx: 2, dy: 2 } });
    edit((report) => removeRow(state.sheet.cells, 3, report));
    expect(nudges()).toEqual(["label-0-1"]);
  });
  it("a row inserted under the Target row shifts the nudges behind it by one drawn series", () => {
    setup("line", ["Target", "A", "B"], { "label-1-0": { dx: 3, dy: 3 }, "label-0-0": { dx: 1, dy: 1 } });
    edit((report) => {
      const at = 3; // between A and B
      const si = insertSeriesRow(state.sheet.cells, at);
      report({ kind: "series-insert", index: si, names: state.sheet.cells.slice(1).map((r) => r[0]) });
    });
    expect(nudges()).toEqual(["label-0-0", "label-2-0"]);
  });
  it("Band rows are counted out for a line", () => {
    setup("line", ["Band low", "Band high", "A", "B"], { "label-1-0": { dx: 3, dy: 3 } });
    edit((report) => removeRow(state.sheet.cells, 3, report));
    expect(nudges()).toEqual(["label-0-0"]);
  });
  it("a kind that keeps an Error row as a series counts it", () => {
    setup("combo", ["Error", "A", "B"], { "label-2-0": { dx: 3, dy: 3 } });
    edit((report) => removeRow(state.sheet.cells, 1, report));
    expect(nudges()).toEqual(["label-1-0"]);
  });
  it("undo puts the nudge back on the same series", () => {
    setup("clustered", ["Target", "A", "B"], { "label-1-0": { dx: 3, dy: 3 } });
    const { changes, pre, post } = edit((report) => removeRow(state.sheet.cells, 2, report));
    expect(nudges()).toEqual(["label-0-0"]);
    undoStructureStep(changes, pre, post);
    expect(nudges()).toEqual(["label-1-0"]);
  });
  it("a decoration that names a series keeps the sheet's numbering, which the engine remaps", () => {
    setup("clustered", ["Target", "A", "B"], {});
    state.decorations = { cagr: { from: 0, to: 1, series: 2 } } as never;
    edit((report) => removeRow(state.sheet.cells, 1, report)); // the Target row: sheet series 0
    expect((state.decorations.cagr as { series: number }).series).toBe(1);
  });
  it("fillBetween, which the engine does not remap, counts drawn series", () => {
    setup("line", ["Target", "A", "B", "C"], {});
    state.decorations = { fillBetween: [1, 2] } as never; // B and C as drawn
    edit((report) => removeRow(state.sheet.cells, 2, report)); // A goes
    expect(state.decorations.fillBetween).toEqual([0, 1]);
  });
});

it("a nudge under a name every object has stays a nudge like the others", () => {
  const hostile = JSON.parse('{"__proto__": {"dx": 1, "dy": 1}, "label-0-0": {"dx": 2, "dy": 2}}');
  setup("clustered", ["A", "B"], hostile);
  edit((report) => removeRow(state.sheet.cells, 2, report));
  const after = state.extras.labelOffsets as unknown as Record<string, unknown>;
  expect(Object.keys(after).sort()).toEqual(["__proto__", "label-0-0"]);
  expect((after as { dx?: number }).dx).toBeUndefined();
});
