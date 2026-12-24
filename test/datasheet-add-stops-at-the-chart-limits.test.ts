// @vitest-environment jsdom
import { afterEach, describe, expect, it } from "vitest";
import { MAX_CATEGORIES, MAX_SERIES } from "../src/core/chart";
import { mountDatasheet } from "../src/taskpane/datasheet";
import type { SheetModel } from "../src/taskpane/sheet-model";

/**
 * "+ Row" and "+ Column" grew the sheet past 256 series and 4,096 categories without a word, and the engine ignored what
 * was beyond. They refuse as Transpose does, counting the header row and the name column as cells.
 */
const sheet = (rows: number, cols: number): SheetModel => ({
  cells: Array.from({ length: rows }, (_, r) =>
    Array.from({ length: cols }, (_, c) => (r && c ? "1" : r || c ? "x" : "")),
  ),
});
const click = (host: HTMLElement, label: string) =>
  [...host.querySelectorAll<HTMLButtonElement>(".sheet-controls button")].find((b) => b.textContent === label)!.click();
function mount(model: SheetModel) {
  const host = document.createElement("div");
  document.body.appendChild(host);
  const notes: unknown[][] = [];
  mountDatasheet(
    host,
    model,
    () => {},
    () => {},
    (...n: unknown[]) => notes.push(n),
  );
  return { host, notes };
}
afterEach(() => {
  document.body.innerHTML = "";
});

describe("+ Row and + Column at the chart's limits", () => {
  it("+ Row refuses a 257th series, and says so", () => {
    const model = sheet(MAX_SERIES + 1, 3);
    const { host, notes } = mount(model);
    click(host, "+ Row");
    expect(model.cells.length).toBe(MAX_SERIES + 1);
    expect(notes.map((n) => n[0])).toEqual(["A chart holds at most {maxSeries} series; nothing was added."]);
  });

  it("+ Row still adds the 256th", () => {
    const model = sheet(MAX_SERIES, 3);
    const { host, notes } = mount(model);
    click(host, "+ Row");
    expect(model.cells.length).toBe(MAX_SERIES + 1);
    expect(notes).toEqual([]);
  });

  it("+ Column refuses a 4,097th category, and says so", () => {
    const model = sheet(3, MAX_CATEGORIES + 1);
    const { host, notes } = mount(model);
    click(host, "+ Column");
    expect(model.cells[0].length).toBe(MAX_CATEGORIES + 1);
    expect(notes.map((n) => n[0])).toEqual(["A chart holds at most {maxCategories} categories; nothing was added."]);
  }, 60000);
});
