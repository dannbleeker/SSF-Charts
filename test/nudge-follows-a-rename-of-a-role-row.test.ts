// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import {
  indexFieldsOf,
  redoStructureStep,
  rolesDiffer,
  shiftIndexFields,
  undoStructureStep,
  type StructureChange,
} from "../src/taskpane/index-shift";
import { state } from "../src/taskpane/pane-state";
import {
  dataToSheet,
  editCell,
  insertSeriesRow,
  reportRowFlips,
  seriesNamesOf,
  seriesRows,
} from "../src/taskpane/sheet-model";
import type { ChartKind } from "../src/core/types";

function setup(kind: ChartKind, names: string[], offsets: Record<string, unknown>) {
  state.kind = kind;
  state.sheet = dataToSheet({
    categories: ["Q1", "Q2"],
    series: names.map((name) => ({ name, values: [1, 2] })),
  });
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
const rename = (row: number, name: string) => edit((report) => editCell(state.sheet.cells, row, 0, name, report));
const N = { dx: 3, dy: 3 };

describe("a label nudge follows its series when a rename changes which rows the engine draws", () => {
  it("renaming a row inserted above B to Target keeps B's nudge on B", () => {
    setup("clustered", ["A", "B"], { "label-1-0": N });
    edit((report) => {
      const si = insertSeriesRow(state.sheet.cells, 2); // between A and B
      report({ kind: "series-insert", index: si, names: seriesNamesOf(state.sheet) });
    });
    expect(nudges()).toEqual(["label-2-0"]);
    rename(2, "Target");
    expect(nudges()).toEqual(["label-1-0"]);
  });

  it("renaming A to Target moves C's nudge up, and renaming back restores it", () => {
    setup("clustered", ["A", "B", "C"], { "label-2-0": N });
    rename(1, "Target");
    expect(nudges()).toEqual(["label-1-0"]);
    rename(1, "A");
    expect(nudges()).toEqual(["label-2-0"]);
  });

  it("typing a name letter by letter into a blank row ends where the finished name would", () => {
    setup("clustered", ["A", "B"], { "label-1-0": N });
    state.sheet.cells.splice(2, 0, ["", "", ""]); // a separator between A and B
    for (const typed of ["T", "Ta", "Tar", "Targ", "Targe", "Target"]) rename(2, typed);
    expect(nudges()).toEqual(["label-1-0"]);
  });

  it("clearing a whole Target row above A moves no nudge, since nothing drawn changed", () => {
    setup("clustered", ["Target", "A", "B"], { "label-0-0": N, "label-1-0": { dx: 1, dy: 1 } });
    edit((report) => {
      const was = seriesRows(state.sheet.cells);
      const namesBefore = seriesNamesOf(state.sheet);
      state.sheet.cells[1] = state.sheet.cells[1].map(() => "");
      reportRowFlips(was, state.sheet.cells, report, namesBefore);
    });
    expect(nudges()).toEqual(["label-0-0", "label-1-0"]);
  });

  it("one rename can change another row's role: renaming A to Error draws the Target row too", () => {
    setup("clustered", ["Target", "A"], { "label-0-0": N });
    expect(rolesDiffer("clustered", ["Target", "A"], ["Target", "Error"])).toBe(true);
    rename(2, "Error");
    expect(nudges()).toEqual(["label-1-0"]);
  });

  it("a row added beside a lone Target, and taken away again, changes the Target's role with it", () => {
    setup("clustered", ["Target"], { "label-0-1": N });
    // Target alone is drawn; with A beside it, only A is, and the Target's own nudge is of no label.
    edit((said) => said({ kind: "series-insert", index: 1, names: ["Target", "A"] }));
    expect(nudges()).toEqual([]);
    setup("clustered", ["Target", "A"], { "label-0-1": N });
    // A goes: Target is drawn again, and A's nudge is not its.
    edit((said) => said({ kind: "series-remove", index: 1, names: ["Target", "A"] }));
    expect(nudges()).toEqual([]);
    // An ordinary row beside two ordinary ones still moves only what stands after it.
    setup("clustered", ["A", "B"], { "label-0-1": N, "label-1-0": N });
    edit((said) => said({ kind: "series-insert", index: 1, names: ["A", "New", "B"] }));
    expect(nudges()).toEqual(["label-0-1", "label-2-0"]);
  });

  it("a rename that changes no role is no structure change", () => {
    expect(rolesDiffer("clustered", ["A", "B"], ["A", "Bee"])).toBe(false);
    expect(rolesDiffer("combo", ["A", "B"], ["A", "Error"])).toBe(false);
  });

  it("Target, Targets, Target keeps the neighbours' nudges", () => {
    setup("clustered", ["A", "Target", "B"], { "label-1-0": N }); // B
    rename(2, "Targets");
    expect(nudges()).toEqual(["label-2-0"]);
    rename(2, "Target");
    expect(nudges()).toEqual(["label-1-0"]);
  });

  it("undo and redo round-trip, and bring back the nudge of the row that stopped being a series", () => {
    setup("clustered", ["A", "B", "C"], { "label-1-0": N, "label-2-0": { dx: 1, dy: 1 } });
    const { changes, pre, post } = rename(2, "Target"); // B stops being drawn: its nudge goes, C's follows
    expect(nudges()).toEqual(["label-1-0"]);
    undoStructureStep(changes, pre, post);
    expect(nudges()).toEqual(["label-1-0", "label-2-0"]);
    redoStructureStep(changes);
    expect(nudges()).toEqual(["label-1-0"]);
    expect((state.extras.labelOffsets as Record<string, unknown>)["label-1-0"]).toEqual({ dx: 1, dy: 1 });
  });
});
