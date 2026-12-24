// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { mountDatasheet } from "../src/taskpane/datasheet";
import type { SheetModel } from "../src/taskpane/sheet-model";
import { MAX_SERIES } from "../src/core/chart";

function mount(model: SheetModel) {
  const host = document.createElement("div");
  document.body.appendChild(host);
  const notes: { message: string; params?: Record<string, string | number> }[] = [];
  let m = model;
  mountDatasheet(
    host,
    m,
    (x) => (m = x),
    undefined,
    (message, params) => notes.push({ message, params }),
  );
  const transpose = () =>
    [...host.querySelectorAll("button")].find((b) => b.textContent?.includes("Transpose"))!.click();
  return { transpose, notes, model: () => m };
}

/** `cats` categories by 3 series, the usual orientation. */
function wide(cats: number): SheetModel {
  const heads = Array.from({ length: cats }, (_, i) => `d${i}`);
  return { cells: [["", ...heads], ...["A", "B", "C"].map((n) => [n, ...heads.map(() => "1")])] };
}

describe("⇄ Transpose never turns more categories into series than a chart holds", () => {
  it("365 categories would be 365 series: refused, sheet unchanged, with a note", () => {
    const sheet = wide(365);
    const before = JSON.stringify(sheet.cells);
    const { transpose, notes, model } = mount(sheet);
    transpose();
    expect(JSON.stringify(model().cells)).toBe(before);
    expect(notes.length).toBe(1);
    expect(notes[0].params).toMatchObject({ series: 365, maxSeries: MAX_SERIES });
  });

  it("exactly 256 categories is allowed and becomes 256 series", () => {
    const { transpose, notes, model } = mount(wide(MAX_SERIES));
    transpose();
    expect(notes).toEqual([]);
    expect(model().cells.length).toBe(MAX_SERIES + 1);
  });
});
