import { describe, expect, it } from "vitest";
import { editCell, type SheetStructureChange } from "../src/taskpane/sheet-model";

// Which columns are scatter points is found by reading the whole sheet, before and after an edit. A chart that follows no
// points (not a scatter or bubble, or with no nudge) has no use for it, and `tracksPoints` false skips it: no "points" change
// is even computed. With it true (the default) the edit is reported as before.
const sheet = () => [
  ["", "A", "B", "C"],
  ["X", "1", "", "3"],
  ["Y", "1", "2", "3"],
];

describe("editCell and the point scan", () => {
  it("reports the column an edit made a point, as before", () => {
    const seen: SheetStructureChange[] = [];
    editCell(sheet(), 1, 2, "2", (c) => seen.push(c));
    expect(seen.map((c) => c.kind)).toEqual(["points"]);
  });

  it("reports nothing when no one follows points, and still makes the edit", () => {
    const seen: SheetStructureChange[] = [];
    const cells = sheet();
    editCell(cells, 1, 2, "2", (c) => seen.push(c), false);
    expect(cells[1][2]).toBe("2");
    expect(seen).toEqual([]);
  });
});
