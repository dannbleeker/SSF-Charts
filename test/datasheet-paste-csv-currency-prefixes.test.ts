import { describe, expect, it } from "vitest";
import { parseClipboardGrid } from "../src/taskpane/clipboard-grid";

// A column of "<currency> <number with a comma>" is one value per line, whatever the case of the currency
// and wherever in the world it is written. Each of these split into two columns.
const oneColumn = [
  "Kč 1.234,50\nKč 2.345,60",
  "kč 12,50\nkč 13,75",
  "Lei 12,50\nLei 13,75",
  "lei 12,50\nLEI 13,75",
  "dkk 12,50\ndkk 13,75",
  "Dkk 12,50\nDkk 13,75",
  "Rp 12,50\nRp 13,75",
  "Php 12,50\nPhp 13,75",
  "php 12,50\nphp 13,75",
  "zl 12,50\nzl 13,75",
  "zł 12,50\nzł 13,75",
  "ZŁ 12,50\nZŁ 13,75",
  "RM 12,50\nRM 13,75",
  "R$ 1.234,50\nR$ 2.345,60",
  "R$1.234,50\nR$2.345,60",
  "CHF 12,50\nchf 13,75",
  "CHF 1'234,50\nCHF 2'345,60",
  "eur 1.234,50\nusd 2.345,60",
  "sek 12,5\nnok 13,5",
];

// Labels that merely look like a short word before a number stay a label and a value.
const twoColumns = [
  "Week 1,5\nWeek 2,8",
  "Wk 1,5\nWk 2,8",
  "Day 1,10\nDay 2,12",
  "Jan 5,3\nFeb 6,4",
  "Lot 12,340\nLot 13,280",
  "Store 1,25\nStore 2,31",
  "Sprint 1,13\nSprint 2,8",
  "Plan 10,3\nPlan 20,4",
  "Year 2023,5\nYear 2024,6",
];

const widths = (t: string) => [...new Set(parseClipboardGrid(t).map((r) => r.length))];

describe("currency prefixes in a pasted column, in any case and any country", () => {
  it.each(oneColumn)("one column: %j", (t) => {
    expect(widths(t)).toEqual([1]);
  });
  it.each(twoColumns)("still two columns: %j", (t) => {
    expect(widths(t)[0]).toBeGreaterThan(1);
  });
});
