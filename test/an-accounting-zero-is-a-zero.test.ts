import { describe, expect, it } from "vitest";
import { rawCellValue } from "../src/taskpane/cell-number";
import { parseClipboardBlock } from "../src/taskpane/clipboard-grid";
import { sheetToData } from "../src/taskpane/sheet-model";

/** Excel's accounting formats show zero as a dash. It was read as an empty cell, and a line broke where the sheet holds 0. */
const valuesOf = (text: string) => {
  const { grid } = parseClipboardBlock(text);
  return sheetToData({ cells: grid } as never).series.map((s) => s.values);
};

describe("a zero in an accounting format", () => {
  it("is a zero beside its currency, on either side", () => {
    for (const cell of [" $ -   ", "$-", "€ -", " kr. -", "-   kr.", " -   € ", "DKK -", "R$ -"])
      expect(rawCellValue(cell.trim()).n, cell).toBe(0);
    expect(valuesOf("\tJan\tFeb\tMar\r\nNet\t $ 1,200 \t $ -   \t $ 900 \r\n")).toEqual([[1200, 0, 900]]);
  });

  it("is a zero in the comma style, told by the blanks behind the dash", () => {
    expect(valuesOf("\tJan\tFeb\tMar\r\nNet\t 1,200.00 \t -   \t 900.00 \r\n")).toEqual([[1200, 0, 900]]);
  });

  it("is a zero with the blanks of any number of decimals or of a currency behind it, as Excel wrote them", () => {
    for (const dash of [" - ", " -  ", " -   ", " -     ", " -       "])
      expect(valuesOf(`\tJan\tFeb\tMar\r\nNet\t 1,200 \t${dash}\t 900 \r\n`), JSON.stringify(dash)).toEqual([
        [1200, 0, 900],
      ]);
  });

  it("is a zero beside numbers of any sign, and with a decimal comma", () => {
    const row = (a: string, b: string) => valuesOf(`\tJan\tFeb\tMar\r\nNet\t${a}\t - \t${b}\r\n`);
    expect(row(" (500)", " (900)")).toEqual([[-500, 0, -900]]);
    expect(row("-500 ", "-900 ")).toEqual([[-500, 0, -900]]);
    for (const [a, b] of [
      [" 1.234.567 ", " 2.500.000 "],
      [" 987,5 ", " 900,5 "],
    ])
      expect(parseClipboardBlock(`\tJan\tFeb\tMar\r\nNet\t${a}\t - \t${b}\r\n`).grid[1][2], a).toBe("0");
  });

  it("is a gap where a dash was typed between blanks", () => {
    expect(valuesOf("\tJan\tFeb\tMar\r\nNet\t1200\t - \t900\r\n")).toEqual([[1200, null, 900]]);
    expect(valuesOf(",Jan,Feb,Mar\r\nNet, 12 , - , 9 \r\n")).toEqual([[12, null, 9]]);
  });

  it("is a zero in a CSV file's text too", () => {
    for (const d of [",", ";"])
      expect(
        valuesOf(
          [
            ["", "Jan", "Feb", "Mar"],
            ["Net", " 5.00 ", " -   ", " 9.00 "],
          ]
            .map((r) => r.join(d))
            .join("\r\n"),
        ),
        d,
      ).toEqual([[5, 0, 9]]);
  });

  it("is a gap where the dash says nothing of a number", () => {
    for (const cell of ["-", "–", "--", "$ - $", "kg -", "- $ 5 -"]) expect(rawCellValue(cell).n, cell).toBeNaN();
    expect(valuesOf("\tJan\tFeb\r\nNet\t-\t3\r\n")).toEqual([[null, 3]]);
  });

  it("costs nothing on a long text", () => {
    const at = performance.now();
    for (const unit of ["$ ", "- ", " - \t", " 1 \t", " (1) \t", "-1 \t", "-1", " (", "\u00a0", "A"]) {
      parseClipboardBlock(unit.repeat(100_000));
      rawCellValue(unit.repeat(100_000));
    }
    expect(performance.now() - at).toBeLessThan(2000);
  });
});
