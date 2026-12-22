// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { bootPane, exportCfg, optionLabel, sleep } from "./helpers/pane-boot";

/**
 * Ctrl+Z / Ctrl+Y of a column insert rebuilds the options panel. `restore` rebuilt it only when an
 * index field moved, so an arrow's "to" box kept the old category count as its value and its max.
 */
const cell = (r: number, c: number) =>
  document.querySelector<HTMLInputElement>(`#datasheet input[data-row="${r}"][data-col="${c}"]`)!;
const addColumn = () =>
  [...document.querySelectorAll<HTMLButtonElement>("#datasheet .sheet-controls button")]
    .find((b) => b.textContent === "+ Column")!
    .click();
const boxes = (label: string) => optionLabel(label)!.querySelectorAll<HTMLInputElement>("input[type=number]");
const key = (k: string) =>
  document.body.dispatchEvent(new KeyboardEvent("keydown", { key: k, ctrlKey: true, bubbles: true }));

describe("undo and redo of a structure edit rebuild the options panel", () => {
  for (const label of ["CAGR arrow", "Difference arrow from"]) {
    for (const how of ["undo", "redo"] as const) {
      it(`${label}: the 'to' box follows the category count after ${how}`, async () => {
        installHost([makeSlide("s1")]);
        await bootPane();
        (document.querySelector('#gallery .thumb[data-kind="clustered"]') as HTMLElement).click();
        await sleep(60);
        const n0 = exportCfg().data.categories.length;
        cell(1, n0).focus();
        addColumn();
        await sleep(50);
        expect(boxes(label)[1].value).toBe(String(n0 + 1));
        key("z");
        await sleep(50);
        expect(exportCfg().data.categories.length).toBe(n0);
        expect(boxes(label)[1].value, "after undo").toBe(String(n0));
        expect(boxes(label)[1].max, "after undo, max").toBe(String(n0));
        if (how === "redo") {
          key("y");
          await sleep(50);
          expect(boxes(label)[1].value, "after redo").toBe(String(n0 + 1));
        }
      });
    }
  }
});
