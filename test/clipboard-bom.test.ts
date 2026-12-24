// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { parseClipboardGrid } from "../src/taskpane/clipboard-grid";

// A UTF-8 file copied from a text editor, or Excel's "Unicode Text" copy, starts with U+FEFF. It is not part of
// the first cell: it used to stay in it ("\uFEFFRegion") and stop a quoted first cell from opening its quote.
describe("a leading byte-order mark in clipboard text", () => {
  it("is not part of the first cell (tab-separated)", () => {
    expect(parseClipboardGrid("\uFEFFRegion\t2024\nA\t1\n")[0][0]).toBe("Region");
  });
  it("is not part of the first cell (comma-separated)", () => {
    expect(parseClipboardGrid("\uFEFFRegion,2024\nA,1\n")[0][0]).toBe("Region");
  });
  it("still lets a quoted first cell open its quote", () => {
    expect(parseClipboardGrid('\uFEFF"Rev\nenue"\t2024\nA\t1\n')).toEqual([
      ["Rev\nenue", "2024"],
      ["A", "1"],
    ]);
  });
  it("only a LEADING mark goes: one inside a cell is data", () => {
    expect(parseClipboardGrid("A\uFEFFB\t1\nC\t2\n")[0][0]).toBe("A\uFEFFB");
  });
});
