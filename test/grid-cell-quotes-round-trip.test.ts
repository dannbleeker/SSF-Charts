// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { mountDatasheet } from "../src/taskpane/datasheet";
import type { SheetModel } from "../src/taskpane/sheet-model";
import { readBreaks, unquoteCell, wireBreakBox } from "../src/taskpane/line-breaks";

// Excel copies a cell in quotes whenever it holds a double quote, a line break or a tab (inner quotes doubled). The
// grid copied a cell that held only `"` bare, and its own paste then read the quotes as CSV syntax and dropped them.
const input = (h: HTMLElement, r: number, c: number) =>
  h.querySelector<HTMLInputElement>(`input[data-row="${r}"][data-col="${c}"]`)!;

function copyOf(el: HTMLInputElement): string {
  el.focus();
  el.setSelectionRange(0, el.value.length);
  const store: Record<string, string> = {};
  const e = new Event("copy", { cancelable: true, bubbles: true }) as ClipboardEvent;
  Object.defineProperty(e, "clipboardData", { value: { setData: (k: string, v: string) => (store[k] = v) } });
  el.dispatchEvent(e);
  return e.defaultPrevented ? store["text/plain"] : el.value; // else the browser copies the selection as it stands
}

function paste(el: HTMLInputElement, text: string): boolean {
  const e = new Event("paste", { cancelable: true, bubbles: true }) as ClipboardEvent;
  Object.defineProperty(e, "clipboardData", { value: { getData: () => text } });
  el.dispatchEvent(e);
  return e.defaultPrevented;
}

const TEXTS = ['"Hello"', '"Quoted" name', '"', '5" pipe', 'say ""hi""', 'a\n"b"', 'tab\tand "q"'];

function mount(text: string) {
  const m: SheetModel = {
    cells: [
      ["", "Q1"],
      [text, "1"],
      ["B", "2"],
    ],
  };
  const h = document.createElement("div");
  document.body.appendChild(h);
  mountDatasheet(h, m, () => {});
  return { m, h };
}

describe("a grid cell that holds a double quote travels as a quoted cell", () => {
  for (const text of TEXTS) {
    it(`copy is quoted: ${JSON.stringify(text)}`, () => {
      const { h } = mount(text);
      expect(copyOf(input(h, 1, 0))).toBe(`"${text.replace(/"/g, '""')}"`);
    });
    it(`grid to grid: ${JSON.stringify(text)}`, () => {
      const { m, h } = mount(text);
      const took = paste(input(h, 2, 0), copyOf(input(h, 1, 0)));
      expect(took).toBe(true);
      expect(m.cells[2][0]).toBe(text);
    });
    it(`grid to a text box: ${JSON.stringify(text)}`, () => {
      const { h } = mount(text);
      const box = document.createElement("input");
      wireBreakBox(box);
      paste(box, copyOf(input(h, 1, 0)));
      expect(readBreaks(box.value)).toBe(text);
    });
  }

  it("a cell with nothing to quote is still left to the browser", () => {
    const { h } = mount("plain");
    expect(copyOf(input(h, 1, 0))).toBe("plain");
  });

  it("a quoted word with no inner quote or break pasted into a box keeps its quotes", () => {
    expect(unquoteCell('"Hello"')).toBeNull();
  });
});
