// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { sampleConfig } from "../src/core/samples";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, optionLabel, sleep } from "./helpers/pane-boot";

const ctrlZ = (el: Element) =>
  el.dispatchEvent(new KeyboardEvent("keydown", { key: "z", ctrlKey: true, bubbles: true, cancelable: true }));
const clickButton = (label: string) =>
  [...document.querySelectorAll<HTMLButtonElement>(".sheet-controls button")]
    .find((b) => b.textContent === label)!
    .click();

describe("undo that rebuilds the chart type tiles", () => {
  it("keeps focus on the tile the person was on", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const tile = () => document.querySelector<HTMLElement>('.thumb[data-kind="line"]')!;
    tile().click();
    await sleep(50);
    // The list closes on a choice: opened again, and the person is on its way through the tiles.
    tile().closest("details")!.open = true;
    const on = tile();
    on.focus();
    expect(document.activeElement).toBe(on);
    ctrlZ(on);
    await sleep(50);
    expect(document.contains(on), "the tiles were rebuilt").toBe(false);
    expect(document.activeElement).toBe(tile());
  });
});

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

it("undo that takes the chart's own palette away keeps focus on the Palette box and its button", async () => {
  installHost([makeSlide("s1")]);
  await bootPane();
  for (const find of ['#options select[aria-label="Palette"]', "#style-deck-theme"]) {
    $<HTMLTextAreaElement>("json-io").value = JSON.stringify({
      ...sampleConfig("stacked"),
      style: { palette: ["#111111", "#222222", "#333333"] },
    });
    $("json-import").click();
    await sleep(100);
    const on = document.querySelector<HTMLElement>(find)!;
    on.focus();
    expect(document.activeElement).toBe(on);
    ctrlZ(on);
    await sleep(50);
    expect(document.contains(on), "the panel was rebuilt").toBe(false);
    expect(document.activeElement, find).toBe(document.querySelector(find));
  }
});
