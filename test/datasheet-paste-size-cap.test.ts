// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { mountDatasheet } from "../src/taskpane/datasheet";
import type { SheetModel } from "../src/taskpane/sheet-model";
import { MAX_SHEET_CELLS } from "../src/taskpane/sheet-budget";

/**
 * A paste may bring 257 x 4097 cells, and the grid mounts one <input> per cell: 128 x 1024 was 131,072 of them in
 * 10 s and 256 x 4096 ran out of memory. The sheet a paste leaves holds at most MAX_SHEET_CELLS, and the note says
 * how much of the block went in.
 */
type Note = [string, Record<string, string | number> | undefined];

function mount(cells: string[][]) {
  const host = document.createElement("div");
  document.body.appendChild(host);
  const model: SheetModel = { cells };
  const notes: Note[] = [];
  const api = mountDatasheet(
    host,
    model,
    () => {},
    () => {},
    (message, params) => notes.push([message, params]),
  );
  return { host, model, notes, api };
}

function paste(host: HTMLElement, rows: number, cols: number, at = "input") {
  const text = Array.from({ length: rows }, () => Array.from({ length: cols }, () => "7").join("\t")).join("\n");
  const ev = new Event("paste", { bubbles: true, cancelable: true }) as Event & { clipboardData: unknown };
  ev.clipboardData = { getData: () => text };
  host.querySelector(at)!.dispatchEvent(ev);
}

const inputs = (host: HTMLElement) => host.querySelectorAll("input").length;
const click = (host: HTMLElement, label: string) =>
  [...host.querySelectorAll("button")].find((b) => b.textContent === label)!.click();
const small = () => [
  ["", "A", "B"],
  ["S1", "1", "2"],
];

describe("a pasted block past the cell budget", () => {
  it("128 x 1024 mounts a bounded grid and says what was left out", () => {
    const { host, model, notes } = mount(small());
    const t = performance.now();
    paste(host, 128, 1024, "input[data-row='1'][data-col='1']");
    const ms = performance.now() - t;
    expect(inputs(host)).toBeLessThanOrEqual(MAX_SHEET_CELLS);
    expect(model.cells.reduce((n, r) => n + r.length, 0)).toBeLessThanOrEqual(MAX_SHEET_CELLS);
    // Alone this is about a second; the bound is loose because the suite runs beside others. The input count is the proof.
    expect(ms).toBeLessThan(10_000);
    const [message, params] = notes[notes.length - 1];
    expect(message).toContain("the datasheet holds at most {maxCells} cells");
    expect(params).toMatchObject({ maxCells: MAX_SHEET_CELLS });
    expect(parseInt(String(params!.rows)) * parseInt(String(params!.cols))).toBeLessThanOrEqual(MAX_SHEET_CELLS);
  }, 60000);

  it("a block that fits goes in whole, with no note", () => {
    const { host, model, notes } = mount(small());
    paste(host, 10, 50, "input[data-row='1'][data-col='1']");
    expect(model.cells.length).toBe(11);
    expect(model.cells[0].length).toBe(51);
    expect(notes).toEqual([]);
  });

  it("the cells already in the sheet are never the ones cut", () => {
    const { host, model } = mount(small());
    paste(host, 100, 4000, "input[data-row='1'][data-col='1']");
    expect(model.cells[0].slice(0, 3)).toEqual(["", "A", "B"]);
    expect(model.cells[1][0]).toBe("S1");
  }, 60000);

  it("+ Row and + Column refuse at the budget and change nothing", () => {
    const cells = Array.from({ length: 5 }, (_, r) => Array.from({ length: 4000 }, (_, c) => (r && c ? "1" : "x")));
    const { host, model, notes } = mount(cells);
    expect(model.cells.length * model.cells[0].length).toBe(20_000);
    click(host, "+ Row");
    click(host, "+ Column");
    expect(model.cells.length).toBe(5);
    expect(model.cells[0].length).toBe(4000);
    expect(notes.map((n) => n[0])).toEqual([
      "The datasheet holds at most {maxCells} cells and this one has {rows} × {cols}; nothing was added.",
      "The datasheet holds at most {maxCells} cells and this one has {rows} × {cols}; nothing was added.",
    ]);
  }, 60000);

  it("a sheet handed over past the budget (an undo, a template) is mounted as a window, kept whole, and said", () => {
    const { host, notes, api } = mount(small());
    const cells = Array.from({ length: 64 }, () => Array.from({ length: 1024 }, () => "1"));
    api.setSheet({ cells });
    expect(inputs(host)).toBeLessThanOrEqual(MAX_SHEET_CELLS);
    expect(cells.length * cells[0].length).toBe(65_536);
    expect(notes[notes.length - 1][0]).toContain("the chart keeps all of its data");
  }, 60000);

  it("Transpose keeps the cell count, so a sheet at the budget stays at it", () => {
    const cells = Array.from({ length: 4000 }, (_, r) => Array.from({ length: 5 }, (_, c) => (r && c ? "1" : "x")));
    const { host, notes } = mount(cells);
    click(host, "⇄ Transpose");
    expect(host.querySelectorAll("tr").length).toBe(5);
    expect(inputs(host)).toBe(20_000);
    expect(notes).toEqual([]);
  }, 60000);
});
