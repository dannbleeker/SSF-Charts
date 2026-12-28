// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { bootPane, exportCfg, optionLabel, sleep } from "./helpers/pane-boot";

/**
 * The CAGR and difference arrow "to category" boxes are built from the category count. They were
 * only rebuilt when an index field moved, so with the arrow unticked a category added, removed or
 * transposed left them naming the old last category.
 */
const cell = (r: number, c: number) =>
  document.querySelector<HTMLInputElement>(`#datasheet input[data-row="${r}"][data-col="${c}"]`)!;
const btn = (label: string) =>
  [...document.querySelectorAll<HTMLButtonElement>("#datasheet .sheet-controls button")].find(
    (b) => b.textContent === label,
  )!;
const boxes = (label: string) => optionLabel(label)!.querySelectorAll<HTMLInputElement>("input[type=number]");
async function clustered() {
  installHost([makeSlide("s1")]);
  await bootPane();
  (document.querySelector('#gallery .thumb[data-kind="clustered"]') as HTMLElement).click();
  await sleep(60);
}

describe("unticked arrow boxes after a structure edit", () => {
  for (const label of ["CAGR arrow", "Difference arrow from"]) {
    it(`${label}: + Column moves the 'to' box and its max to the new last category`, async () => {
      await clustered();
      const n0 = exportCfg().data.categories.length;
      cell(1, n0).focus();
      btn("+ Column").click();
      await sleep(50);
      const n = exportCfg().data.categories.length;
      expect(n).toBe(n0 + 1);
      const to = boxes(label)[1];
      expect(to.value).toBe(String(n));
      expect(to.max).toBe(String(n));
    });

    it(`${label}: Transpose does not leave the 'to' box on a category that is gone`, async () => {
      await clustered();
      btn("⇄ Transpose").click();
      await sleep(50);
      const n = exportCfg().data.categories.length;
      const to = boxes(label)[1];
      expect(Number(to.value), `box says ${to.value}, sheet has ${n} categories`).toBeLessThanOrEqual(n);
      expect(to.max).toBe(String(n));
    });
  }
});

it("the arrow's series box counts series, not the rows of the sheet", async () => {
  await clustered();
  const n = exportCfg().data.series.length;
  btn("+ Row").click();
  await sleep(50);
  const name = cell(n + 1, 0);
  name.value = "100%=";
  name.dispatchEvent(new Event("input", { bubbles: true }));
  name.dispatchEvent(new Event("change", { bubbles: true }));
  await sleep(50);
  expect(exportCfg().data.series).toHaveLength(n);
  expect(document.querySelector<HTMLInputElement>('[aria-label="Difference arrow series"]')!.max).toBe(String(n));
});
