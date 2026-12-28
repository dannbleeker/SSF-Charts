import { describe, expect, it } from "vitest";
import { parseClipboardGrid } from "../src/taskpane/clipboard-grid";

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

// A row label that ends in a number ("Week 1") followed by a comma and a value is a LABEL and a value, not
// a unit-bearing number with a comma inside it. Only a currency (a code or a sign) may stand ahead of a number.
describe("a pasted block's width, pinned over realistic single- and two-column pastes", () => {
  const one: string[] = [
    "3,5 kg\n4,2 kg",
    "DKK 1.234,50\nDKK 2.345,60",
    "USD 1,234\nUSD 5,678",
    "EUR 5,120\nEUR 6,200",
    "1,234 units\n5,678 units",
    "$1,234\n$2,345",
    "$ 1,234\n$ 2,345",
    "€ 1.234,50\n€ 2.345,60",
    "£1,234\n£2,345",
    "kr 12,50\nkr 13,75",
    "kr. 12,50\nkr. 13,75",
    "12,50 kr.\n13,75 kr.",
    "12,5 %\n7,25 %",
    "5,5 %\n6,5 %",
    "-1,5 kg\n-2,5 kg",
    "1.234,50\n2.345,60",
    "1,234\n5,678",
    "CHF 1,234\nCHF 2,345",
    "GBP 12,5\nGBP 13,5",
    "3,5 m²\n4,5 m²\n8,0 m²",
    "1,234 m²\n5,678 m²",
    "12,5 m³\n13,5 m³",
    "12,5 kr./m²\n14,5 kr./m²",
    "12,5 m2/pers.\n14,5 m2/pers.",
    "1,5 CO2\n2,5 CO2",
    "1,5 t CO2e\n2,5 t CO2e",
    "3,5 H2O\n4,5 H2O",
    "1,5m3\n2,5m3",
    "1,5E+06\n2,5E+06",
    "6,5 l/100 km\n7,2 l/100 km",
    "120,5 kg CO2/100 km\n98,2 kg CO2/100 km",
    "3,5 m^2\n4,5 m^2",
    "9,8 m s-2\n1,6 m s-2",
    "2,5 s^-1\n3,5 s^-1",
    "3,5.\n4,5.",
    "kr 12,50.-\nkr 13,50.-",
    "5,5'\n6,5'",
    "1,5 ’\n2,5 ’",
  ];
  // Every way the sheet groups a number, with and without a unit beside it.
  const spelled = [
    "1 234,5",
    "1\u00a0234,5",
    "1\u202f234,5",
    "1'234,5",
    "1.234,5",
    "1,234.5",
    "1,00,000",
    "+1 234,5",
    "-1 234,5",
  ];
  it.each(spelled)("one column with a unit and without: %j", (n) => {
    for (const unit of ["", " kg", " mio.", " m²", "\u00a0t", " kr."])
      for (const other of ["987,5", n])
        for (const row of parseClipboardGrid(`${n}${unit}\n${other}${unit}`)) expect(row, unit).toHaveLength(1);
  });
  const two: string[] = [
    "Week 1,5\nWeek 2,8\nWeek 3,6",
    "Store 1,25\nStore 2,31",
    "Plan 10,3\nPlan 20,4",
    "Q 3,40\nQ 4,55",
    "Region 1,120\nRegion 2,95",
    "Sprint 1,13\nSprint 2,8",
    "Year 2023,5\nYear 2024,6",
    "Q1 2024,5\nQ2 2024,6",
    "FY 2024,100\nFY 2025,150",
    "Jan 5,3\nFeb 6,4",
    "Apple 12,5\nPear 7,3",
    "Italy,1000\nSpain,900",
    "Region,2024,2025\nNorth,100,200",
    "Q1,100,200\nQ2,150,250",
    "Day 1,10\nDay 2,12\nDay 3,9",
    "Team 3,7\nTeam 4,9",
    "Lot 12,340\nLot 13,280",
    "Mio 3,2\nMio 4,2",
    "Item 7,19.5\nItem 8,20.5",
    "Sales,1,234",
    "1,5 Jan 2024\n2,6 Jan 2024",
    "1,10:30\n2,11:45",
    "10,3-5\n20,4-6",
    "1,3/15/2026\n2,4/1/2026",
    "1,2024/25\n2,2025/26",
    "3,5 Jan-2024\n4,6 Jan-2024",
    "01,25,300\n02,30,450\n03,35,500",
    "3,5 Jan-24\n4,6 Jan-24",
    "2023,5 kg\n2024,6 kg",
  ];
  const widthOf = (t: string) => new Set(parseClipboardGrid(t).map((r) => r.length));
  it.each(one)("one column: %j", (t) => {
    expect([...widthOf(t)]).toEqual([1]);
  });
  it.each(two.filter((t) => t !== "Sales,1,234"))("more than one column: %j", (t) => {
    expect([...widthOf(t)][0]).toBeGreaterThan(1);
  });
});
