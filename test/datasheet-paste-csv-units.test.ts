import { describe, expect, it } from "vitest";
import { parseClipboardGrid } from "../src/taskpane/datasheet";

// A column of single values that merely contains one comma each must stay a column. A bare number does
// (datasheet-paste-csv.test.ts); a unit or a currency next to the same number used to split it in two.
describe("a one-column paste of numbers with units or currency stays one column", () => {
  it("'3,5 kg' lines", () => {
    expect(parseClipboardGrid("3,5 kg\n4,2 kg\n5,0 kg")).toEqual([["3,5 kg"], ["4,2 kg"], ["5,0 kg"]]);
  });
  it("'DKK 1.234,50' lines", () => {
    expect(parseClipboardGrid("DKK 1.234,50\nDKK 2.345,60")).toEqual([["DKK 1.234,50"], ["DKK 2.345,60"]]);
  });
  it("'1,234 units' lines", () => {
    expect(parseClipboardGrid("1,234 units\n5,678 units")).toEqual([["1,234 units"], ["5,678 units"]]);
  });
  it("'$1,234' and '12,5 %' lines", () => {
    expect(parseClipboardGrid("$1,234\n$2,345")).toEqual([["$1,234"], ["$2,345"]]);
    expect(parseClipboardGrid("12,5 %\n7,25 %")).toEqual([["12,5 %"], ["7,25 %"]]);
  });
});

describe("a block that is a table still splits", () => {
  it("a header and rows of labels and numbers", () => {
    expect(parseClipboardGrid("Region,2024,2025\nNorth,100,200")).toEqual([
      ["Region", "2024", "2025"],
      ["North", "100", "200"],
    ]);
  });
  it("labels that end in a digit are not a currency prefix", () => {
    expect(parseClipboardGrid("Q1,100,200\nQ2,150,250")).toEqual([
      ["Q1", "100", "200"],
      ["Q2", "150", "250"],
    ]);
  });
  it("a year and a comma are a label and a number, not a decimal", () => {
    expect(parseClipboardGrid("FY 2024,100\nFY 2025,150")).toEqual([
      ["FY 2024", "100"],
      ["FY 2025", "150"],
    ]);
  });
  it("a label with a unit-like second field", () => {
    expect(parseClipboardGrid("North,3 kg\nSouth,4 kg")).toEqual([
      ["North", "3 kg"],
      ["South", "4 kg"],
    ]);
  });
});
