/**
 * A DATA CELL'S TEXT IS BOUNDED BEFORE THE DATASHEET WALKS IT.
 *
 * Only labels went through `capText`. A data cell may hold 32,767 characters of text (`=REPT("x",32767)`), every one
 * of which flows into the European vote and the datasheet reader (~0.27 microseconds a character: a thousand such
 * cells were 6.6 to 14 seconds, and the selection window allows 257 x 4,097 cells). No number, date or percent is a
 * kilobyte long, so a data cell past `MAX_DATA_CELL_CHARS` is a gap. Counted by what the reader is handed, never by
 * the clock.
 */
import { describe, expect, it } from "vitest";
import { MAX_DATA_CELL_CHARS, cellText, readEuropeanText } from "../src/excel/cell-text";

const HOW = { label: false, date1904: false };

describe("cellText past the size of any number", () => {
  it("makes a 32,767-character data cell a gap", () => {
    expect(cellText("x".repeat(32767), undefined, undefined, HOW)).toBe("");
    expect(cellText("1".repeat(MAX_DATA_CELL_CHARS + 1), "@", undefined, HOW)).toBe("");
  });

  it("makes a long formula-looking cell a gap, not a longer text", () => {
    expect(cellText("=" + "1+".repeat(5000), undefined, undefined, HOW)).toBe("");
  });

  it("keeps a text number, with its European separators, up to the bound", () => {
    expect(cellText("1.234,5", "@", undefined, HOW)).toBe("1.234,5");
    expect(cellText("9".repeat(MAX_DATA_CELL_CHARS), "@", undefined, HOW)).toHaveLength(MAX_DATA_CELL_CHARS);
  });

  it("keeps the apostrophe on a short text that starts with =", () => {
    expect(cellText("=1+1", undefined, undefined, HOW)).toBe("'=1+1");
    // The mark a waterfall takes as a total, as `e` is.
    expect(cellText("=", undefined, undefined, HOW)).toBe("=");
    expect(cellText(" = ", undefined, undefined, HOW)).toBe(" = ");
  });

  it("leaves a long LABEL to capText", () => {
    expect(cellText("x".repeat(32767), undefined, "y".repeat(32767), { ...HOW, label: true })).toHaveLength(32767);
  });

  it("hands the European vote nothing long: the cells it walks are gaps", () => {
    const values = [
      ["", "a"],
      ["s", "x".repeat(32767)],
    ];
    const cells = values.map((row, r) =>
      row.map((v, c) => cellText(v, undefined, undefined, { ...HOW, label: r === 0 || c === 0 })),
    );
    expect(cells[1][1]).toBe("");
    expect(readEuropeanText(values, cells)[1][1]).toBe("");
  });
});
