import { describe, expect, it } from "vitest";
import { parseClipboardGrid } from "../src/taskpane/clipboard-grid";

// ISO 4217 codes that are also ordinary words are a currency only in capitals: "Top 10,5" is a label and a value.
describe("a currency code that is also a word needs capitals", () => {
  for (const word of ["Top", "All", "Try", "Pen", "Cup", "Bob", "Mad", "Ron", "Rub", "Mop", "Kgs", "Stn"]) {
    it(`"${word} 10,5" is a label and a value`, () => {
      const rows = [10, 20, 30].map((n, i) => `${word} ${n},${[5, 7, 9][i]}`);
      expect(parseClipboardGrid(rows.join("\n"))).toEqual([
        [`${word} 10`, "5"],
        [`${word} 20`, "7"],
        [`${word} 30`, "9"],
      ]);
    });
  }
  it("the capitals are still a currency", () => {
    expect(parseClipboardGrid("TRY 12,50\nTRY 13,75").map((r) => r.length)).toEqual([1, 1]);
    expect(parseClipboardGrid("MAD 12,50\nMAD 13,75").map((r) => r.length)).toEqual([1, 1]);
  });
});
