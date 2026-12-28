// @vitest-environment jsdom
import { afterEach, describe, expect, it } from "vitest";
import { mountDatasheet } from "../src/taskpane/datasheet";
import { setCellBudgetForTest } from "../src/taskpane/sheet-budget";
import type { SheetModel } from "../src/taskpane/sheet-model";

/**
 * "− Row" and "− Column" act at the last focused cell. Removing the LAST row or column left that cell past the grid, so
 * the cursor was dropped and every further press did nothing and said nothing. A sheet with no cursor (a windowed one
 * before a cell is clicked) says what to do.
 */
const sheet = (rows: number, cols: number): SheetModel => ({
  cells: Array.from({ length: rows }, (_, r) =>
    Array.from({ length: cols }, (_, c) => (r && c ? "1" : r || c ? "x" + r + c : "")),
  ),
});
const click = (host: HTMLElement, label: string) =>
  [...host.querySelectorAll<HTMLButtonElement>(".sheet-controls button")].find((b) => b.textContent === label)!.click();
const focus = (host: HTMLElement, r: number, c: number) =>
  host.querySelector<HTMLInputElement>(`input[data-row="${r}"][data-col="${c}"]`)!.dispatchEvent(new Event("focus"));
function mount(model: SheetModel) {
  const host = document.createElement("div");
  document.body.appendChild(host);
  const notes: unknown[][] = [];
  const api = mountDatasheet(
    host,
    model,
    () => {},
    () => {},
    (...n: unknown[]) => notes.push(n),
  );
  return { host, notes, api };
}
afterEach(() => {
  document.body.innerHTML = "";
  setCellBudgetForTest();
});

describe("− Row and − Column from the end of the sheet and with no cursor", () => {
  it("− Column on the last column keeps working until the sheet is down to its minimum", () => {
    const model = sheet(3, 5);
    const { host } = mount(model);
    focus(host, 1, 4);
    for (let n = 0; n < 5; n++) click(host, "− Column");
    expect(model.cells[0].length).toBe(2);
  });

  it("− Row on the last row keeps working until the sheet is down to its minimum", () => {
    const model = sheet(5, 3);
    const { host } = mount(model);
    focus(host, 4, 1);
    for (let n = 0; n < 5; n++) click(host, "− Row");
    expect(model.cells.length).toBe(2);
  });

  it("an undo leaves the cell where it was, or on the last there is, and a new chart starts at the first", () => {
    const { host, api } = mount(sheet(6, 6));
    focus(host, 4, 5);
    const undone = sheet(6, 6);
    api.setSheet(undone, true);
    click(host, "− Row");
    click(host, "− Column");
    expect(undone.cells.map((r) => r[0])).toEqual(["", "x10", "x20", "x30", "x50"]);
    expect(undone.cells[0]).toEqual(["", "x01", "x02", "x03", "x04"]);
    const smaller = sheet(3, 3);
    api.setSheet(smaller, true);
    click(host, "− Row");
    expect(smaller.cells.map((r) => r[0])).toEqual(["", "x10"]);
    const other = sheet(4, 4);
    api.setSheet(other);
    click(host, "− Row");
    expect(other.cells.map((r) => r[0])).toEqual(["", "x20", "x30"]);
  });

  it("with no cursor they change nothing and say what to do", () => {
    setCellBudgetForTest(400);
    const { host, notes, api } = mount(sheet(3, 3));
    const big = sheet(12, 40);
    api.setSheet(big); // a windowed sheet has no cursor until a cell is clicked
    notes.length = 0; // the sheet's own "shows the first" note
    click(host, "− Row");
    click(host, "− Column");
    expect(big.cells.length).toBe(12);
    expect(big.cells[0].length).toBe(40);
    expect(notes.map((n) => n[0])).toEqual([
      "Click a cell in the row to remove first.",
      "Click a cell in the column to remove first.",
    ]);
  });
});

describe("− Row and − Column that cannot remove anything say why", () => {
  it("the header row and the series-name column", () => {
    const model = sheet(3, 3);
    const { host, notes } = mount(model);
    focus(host, 0, 1);
    click(host, "− Row");
    focus(host, 1, 0);
    click(host, "− Column");
    expect(model.cells.length).toBe(3);
    expect(model.cells[0].length).toBe(3);
    expect(notes.map((n) => n[0])).toEqual([
      "The header row cannot be removed; click a cell in the row to remove first.",
      "The series-name column cannot be removed; click a cell in the column to remove first.",
    ]);
  });

  it("a sheet at its minimum, and nothing is said when something went", () => {
    const model = sheet(2, 2);
    const { host, notes } = mount(model);
    focus(host, 1, 1);
    click(host, "− Row");
    click(host, "− Column");
    expect(notes.map((n) => n[0])).toEqual([
      "A sheet keeps at least one row of data, so nothing was removed.",
      "A sheet keeps at least one column of data, so nothing was removed.",
    ]);
    const big = sheet(3, 3);
    const m = mount(big);
    focus(m.host, 1, 1);
    click(m.host, "− Row");
    click(m.host, "− Column");
    expect(m.notes).toEqual([]);
  });
});
