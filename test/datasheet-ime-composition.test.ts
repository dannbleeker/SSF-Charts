// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { mountDatasheet } from "../src/taskpane/datasheet";
import type { SheetModel } from "../src/taskpane/sheet-model";

const sheet = (): SheetModel => ({
  cells: [
    ["", "A", "B"],
    ["S1", "1", "2"],
    ["S2", "3", "4"],
  ],
});
const cell = (host: HTMLElement, r: number, c: number) =>
  host.querySelector<HTMLInputElement>(`input[data-row="${r}"][data-col="${c}"]`)!;

describe("IME composition in the grid", () => {
  it("keys that belong to the IME candidate window do not move the cell", () => {
    const host = document.createElement("div");
    document.body.appendChild(host);
    mountDatasheet(host, sheet(), () => {});
    const start = cell(host, 1, 1);
    start.focus();
    for (const init of [
      { key: "ArrowDown", isComposing: true },
      { key: "Enter", isComposing: true },
      { key: "ArrowUp", isComposing: true },
      // Browsers that end composition before keydown still report keyCode 229 for the key.
      { key: "Enter", keyCode: 229 },
      { key: "ArrowDown", keyCode: 229 },
    ]) {
      const e = new KeyboardEvent("keydown", { ...init, bubbles: true, cancelable: true });
      start.dispatchEvent(e);
      expect(document.activeElement, `${init.key} ${JSON.stringify(init)} moved the cell`).toBe(start);
      expect(e.defaultPrevented, "the IME's own key was preventDefault()ed").toBe(false);
    }
    host.remove();
  });

  it("the same keys still navigate outside a composition", () => {
    const host = document.createElement("div");
    document.body.appendChild(host);
    mountDatasheet(host, sheet(), () => {});
    cell(host, 1, 1).focus();
    cell(host, 1, 1).dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true, cancelable: true }));
    expect(document.activeElement).toBe(cell(host, 2, 1));
    host.remove();
  });
});
