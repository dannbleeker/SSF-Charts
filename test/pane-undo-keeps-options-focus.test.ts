// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, optionLabel, sleep } from "./helpers/pane-boot";

const ctrlZ = (el: Element) =>
  el.dispatchEvent(new KeyboardEvent("keydown", { key: "z", ctrlKey: true, bubbles: true, cancelable: true }));
const clickButton = (label: string) =>
  [...document.querySelectorAll<HTMLButtonElement>(".sheet-controls button")]
    .find((b) => b.textContent === label)!
    .click();

describe("undo that rebuilds the options panel", () => {
  it("keeps focus on the control the person was in", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    // Tick the CAGR arrow so that a column insert moves an index field, and its undo rebuilds the panel.
    const cb = optionLabel("CAGR arrow").querySelector("input")!;
    cb.checked = true;
    cb.dispatchEvent(new Event("change", { bubbles: true }));
    (document.querySelector('#datasheet input[data-row="1"][data-col="2"]') as HTMLInputElement).focus();
    clickButton("+ Column");
    await sleep(50);
    const grid = optionLabel("Gridlines").querySelector("input")!;
    grid.focus();
    expect(document.activeElement).toBe(grid);
    ctrlZ(grid);
    await sleep(50);
    expect($("options").contains(grid), "the panel was rebuilt, so this is a new control").toBe(false);
    const now = document.activeElement as HTMLElement;
    expect($("options").contains(now), "focus left the options panel").toBe(true);
    expect(now).toBe(optionLabel("Gridlines").querySelector("input"));
  });
});
