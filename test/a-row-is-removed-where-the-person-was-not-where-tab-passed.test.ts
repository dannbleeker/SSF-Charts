// @vitest-environment jsdom
/**
 * "− Row" from the keyboard removed the last row: every cell is a Tab stop, and the cell Tab passed through last was taken for
 * the cell the person had chosen.
 */
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { bootPane } from "./helpers/pane-boot";

const cells = () => [...document.querySelectorAll<HTMLInputElement>("#datasheet input:not([readonly])")];
const cell = (r: number, c: number) =>
  document.querySelector<HTMLInputElement>(`#datasheet input[data-row="${r}"][data-col="${c}"]`)!;
const names = () => cells().flatMap((x) => (x.dataset.col === "0" ? [x.value] : []));
const heads = () => cells().flatMap((x) => (x.dataset.row === "0" ? [x.value] : []));
const button = (label: string) =>
  [...document.querySelectorAll<HTMLButtonElement>("#datasheet button")].find((b) => b.textContent === label)!;
const down = (el: Element, key: string, shiftKey = false) =>
  el.dispatchEvent(new KeyboardEvent("keydown", { key, shiftKey, bubbles: true, cancelable: true }));
/** Tab from the focused cell through every later one to the button, and press it. */
const tabTo = (label: string) => {
  const from = cells().indexOf(document.activeElement as HTMLInputElement);
  for (const next of [...cells().slice(from + 1), button(label)]) {
    down(document.activeElement!, "Tab");
    next.focus();
  }
  down(button(label), "Enter");
  button(label).click();
};
const boot = async () => {
  installHost([makeSlide("s1")]);
  await bootPane();
};

describe("the grid's buttons act on the cell the person chose", () => {
  it("reached with Tab: the row and the column they were in", async () => {
    await boot();
    const [rows, cols] = [names(), heads()];
    cell(1, 1).focus();
    tabTo("− Row");
    expect(names()).toEqual(rows.filter((_, i) => i !== 0));
    cell(1, 1).focus();
    // A key of the person's own chooses the cell, as a click does.
    down(cell(1, 1), "ArrowDown");
    tabTo("− Column");
    expect(heads()).toEqual(cols.filter((_, i) => i !== 0));
  });

  it("back with Shift+Tab, whose Shift goes down first", async () => {
    await boot();
    const rows = names();
    cell(2, 1).focus();
    down(cell(2, 1), "Shift", true);
    down(cell(2, 1), "Tab", true);
    cell(2, 0).focus();
    down(cell(2, 0), "Shift", true);
    down(cell(2, 0), "Tab", true);
    cell(1, 1).focus();
    down(button("− Row"), "Enter");
    // Enter on the button is no choice of a cell.
    button("− Row").click();
    expect(names()).toEqual(rows.filter((_, i) => i !== 1));
  });

  it("a cell a screen reader moves to, with no key and no click, after a Tab", async () => {
    await boot();
    const rows = names();
    cell(1, 1).focus();
    down(cell(1, 1), "Tab");
    cell(1, 2).focus();
    cell(1, 2).dispatchEvent(new KeyboardEvent("keyup", { key: "Tab", bubbles: true }));
    cell(3, 1).focus();
    button("− Row").click();
    expect(names()).toEqual(rows.filter((_, i) => i !== 2));
  });

  it("CONTROL: the mouse on a button acts on the cell the person is in, also where Tab brought them", async () => {
    await boot();
    const rows = names();
    cell(1, 1).focus();
    down(cell(1, 1), "Tab");
    cell(2, 1).focus();
    button("− Row").dispatchEvent(new MouseEvent("pointerdown", { bubbles: true }));
    button("− Row").focus();
    button("− Row").click();
    expect(names()).toEqual(rows.filter((_, i) => i !== 1));
  });
});
