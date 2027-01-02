import { describe, expect, it } from "vitest";
import { parseClipboardGrid } from "../src/taskpane/clipboard-grid";

/**
 * THE CLIPBOARD IS QUOTED TSV, AND THIS USED TO SPLIT IT ON NEWLINES.
 *
 * Two defects in three lines, both found 2026-09-28.
 *
 * QUOTES. Excel's `text/plain` clipboard quotes any cell holding a line break,
 * a tab or a double quote, and keeps the break inside the quotes — the same
 * convention it uses for CSV. The paste handler did
 * `text.replace(/\r/g,"").split("\n")` and then `split("\t")` per row, so a
 * wrapped header (Alt+Enter inside a cell — the most ordinary thing in a
 * finance table) was read as the end of a row. One pasted row became two and
 * every later row landed on the wrong series, silently. Same family as the
 * CHAR(11)/CHAR(10) lesson: the character Alt+Enter actually produces is the
 * one nothing was looking for.
 *
 * TRAILING BLANKS. Excel appends exactly ONE row terminator; the old code
 * popped empty lines in a `while`. In a single-column copy a blank CELL is an
 * empty line — the comment it sat under said exactly that — so copying
 * `10, 20, 30, <blank>, <blank>` wrote three cells and left the sheet's old
 * fourth and fifth values showing underneath.
 */
describe("reading a clipboard block", () => {
  it("keeps a line break that lives inside a quoted cell", () => {
    // A1 = "Revenue" + Alt+Enter + "(EURm)", then two year columns.
    const clip = '"Revenue\n(EURm)"\t2024\t2025\r\nEnterprise\t34\t40\r\nSMB\t22\t26\r\n';
    const grid = parseClipboardGrid(clip);
    expect(
      grid.length,
      `the in-cell line break was read as a row terminator, so ${grid.length} rows came out of a ` +
        `3-row paste and every later row landed on the wrong series`,
    ).toBe(3);
    expect(grid[0]).toEqual(["Revenue\n(EURm)", "2024", "2025"]);
    expect(grid[1]).toEqual(["Enterprise", "34", "40"]);
    expect(grid[2]).toEqual(["SMB", "22", "26"]);
  });

  it("keeps a tab that lives inside a quoted cell", () => {
    expect(parseClipboardGrid('"a\tb"\tc\r\n')).toEqual([["a\tb", "c"]]);
  });

  it("reads Excel's doubled quote as one literal quote", () => {
    expect(parseClipboardGrid('"say ""hi"""\tx\r\n')).toEqual([['say "hi"', "x"]]);
  });

  it("treats a quote that does not open a cell as data", () => {
    // `5" pipe` is a measurement, not a quoted cell.
    expect(parseClipboardGrid('5" pipe\t12\r\n')).toEqual([['5" pipe', "12"]]);
  });

  it("drops exactly one trailing terminator, not every trailing blank", () => {
    // Five cells down a column, the last two deliberately empty.
    const grid = parseClipboardGrid("10\r\n20\r\n30\r\n\r\n\r\n");
    expect(
      grid.length,
      `a single-column paste ending in blank cells came back ${grid.length} rows long. The blanks are ` +
        `the user's data; dropping them leaves the sheet's OLD values showing underneath.`,
    ).toBe(5);
    expect(grid).toEqual([["10"], ["20"], ["30"], [""], [""]]);
  });

  it("keeps interior blanks, which is what the old code got right", () => {
    // The regression guard for the fix that came before this one.
    expect(parseClipboardGrid("10\r\n\r\n30\r\n")).toEqual([["10"], [""], ["30"]]);
  });

  it("still reads an ordinary rectangular block", () => {
    expect(parseClipboardGrid("a\tb\r\nc\td\r\n")).toEqual([
      ["a", "b"],
      ["c", "d"],
    ]);
    // A multi-column blank row arrives as tabs, and must survive as one.
    expect(parseClipboardGrid("a\tb\r\n\t\r\nc\td\r\n")).toEqual([
      ["a", "b"],
      ["", ""],
      ["c", "d"],
    ]);
  });

  it("survives a block with no trailing terminator at all", () => {
    // Not every source appends one; dropping a real row would be worse than
    // keeping a blank.
    expect(parseClipboardGrid("a\tb\r\nc\td")).toEqual([
      ["a", "b"],
      ["c", "d"],
    ]);
  });

  it("handles a lone \\r as a row break, as the old code did", () => {
    expect(parseClipboardGrid("a\rb")).toEqual([["a"], ["b"]]);
  });
});

describe("a one-column paste whose heading ends on a unit", () => {
  const UNITS = [
    "mio.kr.",
    "mia.kr.",
    "mia. kr.",
    "tDKK",
    "TDKK",
    "t.DKK",
    "DKKt",
    "Units",
    "Hours",
    "Percent",
    "Pct.",
    "thousands of DKK",
    "t CO2e",
    "kg CO2e",
    "m3",
    "FTEs",
    "weeks",
    "months",
    "years",
  ];

  it.each(UNITS)("is one column over 'Sales, %s'", (unit) => {
    const grid = parseClipboardGrid(`Sales, ${unit}\n1,5\n2,5`);
    expect(grid.map((r) => r.length)).toEqual([1, 1, 1]);
  });

  it("still splits a heading that names two columns", () => {
    expect(parseClipboardGrid("Month, Sales\n1,5\n2,5")[0]).toHaveLength(2);
  });
});

describe("more units a heading ends on", () => {
  const heads = [
    "antal",
    "KG",
    "Kg",
    "Km",
    "M2",
    "tons",
    "styk",
    "1000 kr.",
    "1000 DKK",
    "tusind kr.",
    "i mio. kr.",
    "DKK in millions",
    "EUR M",
    "BN DKK",
    "minutes",
    "seconds",
    "tCO2e",
    "ktCO2e",
    "kt",
    "GB",
    "MB",
    "per cent",
    "% of total",
    "(%)",
    "kr/m2",
    "index",
    "Headcount",
  ];
  it.each(heads)("keeps 'Sales, %s' one column", (unit) => {
    expect(parseClipboardGrid(`Sales, ${unit}\n12,5\n13,5`).map((r) => r.length)).toEqual([1, 1, 1]);
  });

  it("does not stall on a crafted heading", () => {
    const t = performance.now();
    parseClipboardGrid(`a, ${"t kr. ".repeat(6)}t.!\n1,5\n2,5`);
    expect(performance.now() - t).toBeLessThan(200);
  });
});

describe("a heading that ends on a word a column is named by", () => {
  it.each([
    "Month, Index\n1,100\n2,104\n3,99",
    "Age, antal\n18,230\n19,410\n20,3",
    "Floor, M2\n1,450\n2,300\n3,120",
    "Shop, Headcount\n101,12\n102,9\n103,4",
  ])("stays two columns where its rows are numbered: %s", (text) => {
    expect(parseClipboardGrid(text)[1]).toHaveLength(2);
  });

  it.each(["EUR/MWh", "DKK/kWh", "DKK/tCO2e", "g CO2/kWh", "km/h", "l/100 km", "DKK/share", "DKK 000", "%-point"])(
    "keeps 'Price, %s' one column",
    (unit) => {
      expect(parseClipboardGrid(`Price, ${unit}\n12,5\n13,5`)).toEqual([[`Price, ${unit}`], ["12,5"], ["13,5"]]);
    },
  );
});
