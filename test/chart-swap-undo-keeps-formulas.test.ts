// @vitest-environment jsdom
import { afterAll, describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { bootPane, sleep } from "./helpers/pane-boot";

afterAll(async () => {
  await sleep(250);
});

const cell = (r: number, c: number) =>
  document.querySelector<HTMLInputElement>(`#datasheet input[data-row="${r}"][data-col="${c}"]`)!;
const typeCell = (r: number, c: number, v: string) => {
  const el = cell(r, c);
  el.value = v;
  el.dispatchEvent(new Event("input", { bubbles: true }));
};
const key = (k: string) =>
  document.dispatchEvent(new KeyboardEvent("keydown", { key: k, ctrlKey: true, bubbles: true, cancelable: true }));

describe("Ctrl+Z after a chart swap puts the typed grid back, formulas and all", () => {
  it("a formula cell is still a formula after undoing a type pick, and a number after redo", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    typeCell(1, 1, "10");
    typeCell(1, 2, "=B2*2");
    expect(cell(1, 2).value).toBe("=B2*2");
    (document.querySelector(`#gallery .thumb[data-kind="pie"]`) as HTMLElement).click();
    await sleep(100);
    key("z");
    expect(cell(1, 2).value, "undo turned the formula into its number").toBe("=B2*2");
    expect(cell(1, 1).value).toBe("10");
    key("y");
    await sleep(50);
    expect(cell(1, 2).value, "redo of the pick shows the picked chart's own data").not.toBe("=B2*2");
  });
});

describe("a swap is its own undo step, apart from an edit made just before it", () => {
  it("a row added and a value typed inside the preview's debounce window undo one step at a time", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const rows = () => document.querySelectorAll("#datasheet tr").length;
    const before = rows();
    typeCell(1, 1, "42");
    [...document.querySelectorAll<HTMLButtonElement>("#datasheet button")]
      .find((b) => b.textContent === "+ Row")!
      .click();
    expect(rows()).toBe(before + 1);
    // No wait: the 80 ms render debounce of those edits is still pending when the swap arrives.
    (document.querySelector(`#gallery .thumb[data-kind="pie"]`) as HTMLElement).click();
    await sleep(100);
    key("z");
    await sleep(50);
    expect(rows(), "the first undo should only undo the swap").toBe(before + 1);
    expect(cell(1, 1).value).toBe("42");
    key("z");
    await sleep(50);
    expect(rows(), "the second undo takes the row back").toBe(before);
    expect(cell(1, 1).value).toBe("42");
  });
});
