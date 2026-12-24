// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { mountDatasheet } from "../src/taskpane/datasheet";
import { transposeSheet, type SheetModel } from "../src/taskpane/sheet-model";
import { MAX_SHEET_ROWS } from "../src/taskpane/clipboard-grid";

function paste(el: HTMLInputElement, text: string) {
  const ev = new Event("paste", { bubbles: true, cancelable: true }) as ClipboardEvent;
  Object.defineProperty(ev, "clipboardData", { value: { getData: () => text } });
  el.dispatchEvent(ev);
  return ev.defaultPrevented;
}
function mount(model: SheetModel) {
  const host = document.createElement("div");
  document.body.appendChild(host);
  const notes: unknown[] = [];
  let m = model;
  mountDatasheet(
    host,
    m,
    (x) => (m = x),
    undefined,
    (message, params) => notes.push({ message, params }),
  );
  return {
    at: (r: number, c: number) => host.querySelector<HTMLInputElement>(`input[data-row="${r}"][data-col="${c}"]`)!,
    notes,
    model: () => m,
  };
}

/** 365 categories x `series` series, transposed: a row per category, 366 rows. */
function longSheet(series: number): SheetModel {
  const cats = Array.from({ length: 365 }, (_, i) => `d${i}`);
  const base: SheetModel = {
    cells: [["", ...cats], ...Array.from({ length: series }, (_, s) => ["S" + s, ...cats.map(() => "1")])],
  };
  return transposeSheet(base);
}

describe("a paste into a sheet longer than a chart's series count", () => {
  it("a single number on a row past 257 of a transposed sheet is left to the browser, with no note", () => {
    const { at, model, notes } = mount(longSheet(3));
    expect(model().cells.length).toBe(366);
    // A plain one-cell paste is the input's own to take; it was taken over and refused ("the first 0 rows").
    expect(paste(at(300, 1), "42\n"), JSON.stringify(notes)).toBe(false);
    expect(notes).toEqual([]);
  });

  it("a block landing inside the existing rows is written whole, with no note", () => {
    const { at, model, notes } = mount(longSheet(3));
    paste(at(300, 1), "7\t8\n9\t10\n");
    expect(model().cells[300].slice(1, 3)).toEqual(["7", "8"]);
    expect(model().cells[301].slice(1, 3)).toEqual(["9", "10"]);
    expect(notes).toEqual([]);
  });

  it("a block that would extend the sheet past what a chart holds is still cut", () => {
    const { at, model, notes } = mount(longSheet(3));
    const rows = MAX_SHEET_ROWS - 1; // 256 rows from row 300 ends at row 555
    const many = Array.from({ length: rows }, (_, i) => String(i)).join("\n") + "\n";
    paste(at(300, 1), many);
    // The sheet had 366 rows and a chart holds 257: nothing may reach past the larger of the two.
    expect(model().cells.length).toBe(366 > MAX_SHEET_ROWS ? 366 : MAX_SHEET_ROWS);
    expect(notes.length).toBe(1);
  });
});
