// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { mountDatasheet } from "../src/taskpane/datasheet";
import { parseClipboardGrid } from "../src/taskpane/clipboard-grid";
import type { SheetModel } from "../src/taskpane/sheet-model";
import { unquoteCell } from "../src/taskpane/line-breaks";
import { MAX_CATEGORIES, MAX_SERIES } from "../src/core/chart";

// A chart keeps 4096 categories x 256 series. The grid is the pane's own, and a paste used to grow it to whatever the
// clipboard held: one <input> with listeners per cell, 3 MB of newlines = 3,000,000 rows, 10 MB = out of memory.
const ROWS = MAX_SERIES + 1; // series plus the header row
const COLS = MAX_CATEGORIES + 1; // categories plus the name column

function paste(el: HTMLInputElement, text: string): { prevented: boolean; notes: string[] } {
  const ev = new Event("paste", { bubbles: true, cancelable: true }) as ClipboardEvent;
  Object.defineProperty(ev, "clipboardData", { value: { getData: () => text } });
  el.dispatchEvent(ev);
  return { prevented: ev.defaultPrevented, notes: [] };
}

function mount() {
  const host = document.createElement("div");
  document.body.appendChild(host);
  let model: SheetModel = {
    cells: [
      ["", "A", "B"],
      ["S", "1", "2"],
    ],
  };
  const notes: { message: string; params?: Record<string, string | number> }[] = [];
  mountDatasheet(
    host,
    model,
    (m) => (model = m),
    undefined,
    (message, params) => notes.push({ message, params }),
  );
  const at = (r: number, c: number) => host.querySelector<HTMLInputElement>(`input[data-row="${r}"][data-col="${c}"]`)!;
  return { host, at, notes, model: () => model };
}

describe("a pasted block is bounded by what a chart can hold", () => {
  it("parseClipboardGrid stops at the chart's rows and columns, and is cheap about it", () => {
    const t0 = performance.now();
    expect(parseClipboardGrid("\n".repeat(3_000_000)).length).toBeLessThanOrEqual(ROWS);
    expect(parseClipboardGrid(Array.from({ length: 6000 }, (_, r) => String(r)).join("\r\n")).length).toBe(ROWS);
    expect(parseClipboardGrid(Array.from({ length: 9000 }, (_, c) => String(c)).join("\t"))[0].length).toBe(COLS);
    expect(performance.now() - t0).toBeLessThan(5000);
  });

  it("6000 one-cell rows land as the first rows only, and the pane says so", () => {
    const { at, notes, model } = mount();
    const text = Array.from({ length: 6000 }, (_, r) => String(r)).join("\r\n") + "\r\n";
    paste(at(1, 1), text);
    expect(model().cells.length).toBe(ROWS);
    expect(notes.length).toBe(1);
    expect(notes[0].message).toContain("Pasted the first");
    expect(notes[0].params).toMatchObject({
      rows: `${ROWS - 1} rows`,
      cols: "1 column",
      categories: `${MAX_CATEGORIES} categories`,
      series: MAX_SERIES,
    });
  });

  it("a block that fits is pasted whole with no note", () => {
    const { at, notes, model } = mount();
    paste(at(1, 1), "1\t2\n3\t4\n");
    expect(model().cells[2].slice(1, 3)).toEqual(["3", "4"]);
    expect(notes).toEqual([]);
  });

  it("the room is counted from where the block lands", () => {
    const { at, notes, model } = mount();
    const text = Array.from({ length: 300 }, (_, r) => String(r)).join("\n");
    paste(at(1, 1), text);
    expect(model().cells.length).toBe(ROWS);
    expect(notes.length).toBe(1);
  });

  it("a 10 MB quoted single-line paste does not overflow the stack in unquoteCell", () => {
    const text = '"' + "x".repeat(10_000_000) + '\n"';
    expect(() => unquoteCell(text)).not.toThrow();
    expect(unquoteCell(text)).toBe("x".repeat(10_000_000) + "\n");
    expect(unquoteCell('"' + "x".repeat(10_000_000) + '"')).toBeNull();
  });
});
