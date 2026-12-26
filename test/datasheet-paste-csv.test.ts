// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { mountDatasheet } from "../src/taskpane/datasheet";
import { parseClipboardGrid } from "../src/taskpane/clipboard-grid";
import type { SheetModel } from "../src/taskpane/sheet-model";

describe("a pasted block with no tabs that is really CSV", () => {
  it("comma-separated lines split into columns", () => {
    expect(parseClipboardGrid("Region,2024,2025\nEMEA,10,12\n")).toEqual([
      ["Region", "2024", "2025"],
      ["EMEA", "10", "12"],
    ]);
  });
  it("semicolon-separated lines (decimal-comma Excel) split on the semicolon", () => {
    expect(parseClipboardGrid("Region;2024;2025\r\nEMEA;1,5;2,5\r\n")).toEqual([
      ["Region", "2024", "2025"],
      ["EMEA", "1,5", "2,5"],
    ]);
  });
  it("a double-quoted field keeps its commas", () => {
    expect(parseClipboardGrid('Name,Sales\n"Smith, John",10\n')).toEqual([
      ["Name", "Sales"],
      ["Smith, John", "10"],
    ]);
  });
  it("tab paste is unchanged, whatever commas the cells hold", () => {
    expect(parseClipboardGrid("a,b\tc\nd,e\tf\n")).toEqual([
      ["a,b", "c"],
      ["d,e", "f"],
    ]);
  });
  it("one line is one value: 1,234 and a single CSV-looking line stay whole", () => {
    expect(parseClipboardGrid("1,234")).toEqual([["1,234"]]);
    expect(parseClipboardGrid("1,234\r\n")).toEqual([["1,234"]]);
    expect(parseClipboardGrid("a,b,c")).toEqual([["a,b,c"]]);
  });
  it("a column of numbers with commas stays a column (thousands or decimal commas)", () => {
    expect(parseClipboardGrid("1,234\n5,678\n")).toEqual([["1,234"], ["5,678"]]);
    expect(parseClipboardGrid("1,5\n2,5\n3,5")).toEqual([["1,5"], ["2,5"], ["3,5"]]);
  });
  it("a CSV of digits only splits: they are fields, not one number with commas", () => {
    expect(parseClipboardGrid("1,2,3\n4,5,6")).toEqual([
      ["1", "2", "3"],
      ["4", "5", "6"],
    ]);
    expect(parseClipboardGrid("2023,2024,2025\n10,20,30")).toEqual([
      ["2023", "2024", "2025"],
      ["10", "20", "30"],
    ]);
  });
  it("two-digit pairs and thousands stay a column: they can be 10.2 and 1,234", () => {
    expect(parseClipboardGrid("10,20\n30,40")).toEqual([["10,20"], ["30,40"]]);
    expect(parseClipboardGrid("1,234\n5,678")).toEqual([["1,234"], ["5,678"]]);
  });
  it("a CSV typed with a space after every comma splits when it has more than two fields", () => {
    expect(parseClipboardGrid("Region, 2024, 2025\nNord, 10, 12")).toEqual([
      ["Region", " 2024", " 2025"],
      ["Nord", " 10", " 12"],
    ]);
  });
  it("a column of names written 'Last, First' stays a column", () => {
    expect(parseClipboardGrid("Smith, John\nDoe, Jane\n")).toEqual([["Smith, John"], ["Doe, Jane"]]);
  });
  it("a column of Excel's long dates stays one column", () => {
    for (const days of [
      ["Monday, January 5, 2026", "Tuesday, January 6, 2026", "Wednesday, January 7, 2026"],
      ["Mon, Jan 5, 2026", "Tue, Jan 6, 2026"],
      ["Mon., Jan 5, 2026", "Tue., Jan 6, 2026"],
      ["Jan 5, 2026, 10:30 AM", "Jan 6, 2026, 11:00 AM"],
      ["Mon, 5 Jan 2026", "Tue, 6 Jan 2026"],
      ["Mon, 5 Jan 2026 10:30", "Tue, 6 Jan 2026, 11:00"],
      ["Monday, January 5, 2026, 10:30 AM", "Tuesday, January 6, 2026 11:00 AM"],
      ["Jan 5, 2026, 10:30 AM GMT+1", "Jan 6, 2026, 10:30:15.250"],
    ])
      expect(parseClipboardGrid(days.join("\r\n") + "\r\n")).toEqual(days.map((d) => [d]));
  });
  it("CONTROL: a table whose rows start on a weekday or a month still splits", () => {
    expect(parseClipboardGrid("Mon,10,20\nTue,11,21\n")).toEqual([
      ["Mon", "10", "20"],
      ["Tue", "11", "21"],
    ]);
    for (const table of [
      "Jan 5,100,200\nJan 12,110,210",
      "Mar 1, 2026, 150\nMar 2, 2026, 160",
      "May 5,2026,1\nMay 6,2026,2",
      "Mon, 5 Jan 2026, 150\nTue, 6 Jan 2026, 160",
    ])
      expect(parseClipboardGrid(table + "\n")[0]).toHaveLength(3);
    expect(parseClipboardGrid("Monday, January 5, 2026, 150\nTuesday, January 6, 2026, 160\n")[0]).toHaveLength(4);
    expect(parseClipboardGrid("Jan 5,10\nJan 12,11\nJan 19,12\n")[0]).toHaveLength(2);
    expect(parseClipboardGrid("Week 5, 2026, 10\nWeek 6, 2026, 11\n")[0]).toHaveLength(3);
    expect(parseClipboardGrid("Jan,10,20\nFeb,11,21\n")).toEqual([
      ["Jan", "10", "20"],
      ["Feb", "11", "21"],
    ]);
  });
  it("ragged lines are not a table", () => {
    expect(parseClipboardGrid("a,b,c\nd,e\n")).toEqual([["a,b,c"], ["d,e"]]);
  });
  it("pasting CSV into the grid fills the cells", () => {
    const host = document.createElement("div");
    document.body.appendChild(host);
    let model: SheetModel = {
      cells: [
        ["", "A"],
        ["S", "1"],
      ],
    };
    mountDatasheet(host, model, (m) => (model = m));
    const ev = new Event("paste", { bubbles: true, cancelable: true }) as any;
    ev.clipboardData = { getData: () => "x,2024,2025\nEMEA,10,12\n" };
    host.querySelector<HTMLInputElement>('input[data-row="0"][data-col="0"]')!.dispatchEvent(ev);
    expect(ev.defaultPrevented).toBe(true);
    expect(model.cells.slice(0, 2)).toEqual([
      ["x", "2024", "2025"],
      ["EMEA", "10", "12"],
    ]);
  });
});
