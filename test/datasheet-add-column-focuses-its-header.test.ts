// @vitest-environment jsdom
import { afterEach, describe, expect, it } from "vitest";
import { mountDatasheet } from "../src/taskpane/datasheet";
import type { SheetModel } from "../src/taskpane/sheet-model";

/**
 * "+ Column" on a wide sheet added the column where the cursor is, which can be past the edge of the grid's own scroll box:
 * the click seemed to do nothing (nit 2). Focus now goes to the new column's header, and the grid is scrolled to show it.
 */
const wide = (cols: number): SheetModel => ({
  cells: [
    ["", ...Array.from({ length: cols }, (_, i) => `C${i + 1}`)],
    ["S1", ...Array.from({ length: cols }, (_, i) => String(i + 1))],
  ],
});
const cell = (host: HTMLElement, r: number, c: number) =>
  host.querySelector<HTMLInputElement>(`input[data-row="${r}"][data-col="${c}"]`)!;
const click = (host: HTMLElement, label: string) =>
  [...host.querySelectorAll<HTMLButtonElement>(".sheet-controls button")].find((b) => b.textContent === label)!.click();
const mount = (cols: number) => {
  const host = document.createElement("div");
  document.body.appendChild(host);
  mountDatasheet(host, wide(cols), () => {});
  return host;
};
afterEach(() => {
  document.body.innerHTML = "";
  delete (HTMLElement.prototype as { scrollIntoView?: unknown }).scrollIntoView;
});

describe("+ Column", () => {
  it("focuses the new column's header and scrolls it into view", () => {
    const scrolled: HTMLElement[] = [];
    HTMLElement.prototype.scrollIntoView = function (this: HTMLElement) {
      scrolled.push(this);
    };
    const host = mount(12);
    cell(host, 1, 3).focus();
    click(host, "+ Column");
    const now = document.activeElement as HTMLInputElement;
    expect(now.dataset.row, "focus is not on a header").toBe("0");
    expect(now.dataset.col, "focus is not on the column that was added after the cursor's").toBe("4");
    expect(now.value, "the new column's header is empty and waiting for a name").toBe("");
    expect(scrolled).toEqual([now]);
  });

  it("a column added at the right edge of a wide sheet gets the focus too", () => {
    const host = mount(14);
    cell(host, 1, 14).focus();
    click(host, "+ Column");
    expect((document.activeElement as HTMLInputElement).dataset.col).toBe("15");
  });

  it("CONTROL: + Row leaves focus where it was, as it did", () => {
    const host = mount(12);
    cell(host, 1, 3).focus();
    click(host, "+ Row");
    const now = document.activeElement as HTMLInputElement;
    expect([now.dataset.row, now.dataset.col], "focus moved to a header").toEqual(["1", "3"]);
  });

  it("a host without scrollIntoView still focuses the header (the focus half alone)", () => {
    const host = mount(12);
    cell(host, 1, 2).focus();
    click(host, "+ Column");
    expect((document.activeElement as HTMLInputElement).dataset.col).toBe("3");
  });
});
