// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { wireBreakCopy } from "../src/taskpane/line-breaks";

function copyOf(el: HTMLInputElement, a: number, b: number): string {
  el.focus();
  el.setSelectionRange(a, b);
  const store: Record<string, string> = {};
  const e = new Event("copy", { cancelable: true, bubbles: true }) as ClipboardEvent;
  Object.defineProperty(e, "clipboardData", { value: { setData: (k: string, v: string) => (store[k] = v) } });
  el.dispatchEvent(e);
  return e.defaultPrevented ? store["text/plain"] : el.value.slice(a, b);
}
function cell(value: string): HTMLInputElement {
  const el = document.createElement("input");
  el.value = value;
  document.body.appendChild(el);
  wireBreakCopy(el, true);
  return el;
}

describe("copying out of a grid cell", () => {
  it("the whole cell with a quote is wrapped, as Excel copies a cell", () => {
    const el = cell('5" pipe');
    expect(copyOf(el, 0, 7)).toBe('"5"" pipe"');
  });
  it("a selection inside the cell is the literal text it shows", () => {
    const el = cell('5" pipe');
    expect(copyOf(el, 0, 2)).toBe('5"');
  });
  it("a partial selection with a tab is still wrapped, since a bare tab would split the cell where it lands", () => {
    const el = cell("a\tb c");
    expect(copyOf(el, 0, 3)).toBe('"a\tb"');
  });
});
