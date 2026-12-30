// @vitest-environment jsdom
/** A logarithmic axis is never broken, so the pane greys the Axis break boxes while Log scale is ticked. */
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { bootPane, importConfig } from "./helpers/pane-boot";

describe("axis break on a log scale", () => {
  it("is greyed while the box is ticked, and comes back", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importConfig({ kind: "clustered", data: { categories: ["a"], series: [{ name: "x", values: [5] }] } });
    const from = () => document.querySelector<HTMLInputElement>('[aria-label="Axis break from value"]')!;
    const log = () =>
      [...document.querySelectorAll("label")].find((l) => l.textContent === " log scale")!.querySelector("input")!;
    log().click();
    expect(from().disabled).toBe(true);
    log().click();
    expect(from().disabled).toBe(false);
  });
});

describe("axis break with Log scale ticked and nothing over zero", () => {
  it("stays live, as the axis is an ordinary one", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importConfig({
      kind: "clustered",
      logScale: true,
      data: { categories: ["a"], series: [{ name: "x", values: [-5] }] },
    });
    expect(document.querySelector<HTMLInputElement>('[aria-label="Axis break from value"]')!.disabled).toBe(false);
  });
});

describe("the excel fake's counts", () => {
  it("are there only once loaded", async () => {
    const { installExcel } = await import("./helpers/excel-fake-sheet");
    await installExcel();
    const g = globalThis as any;
    await g.Excel.run(async (ctx: any) => {
      const range = ctx.workbook.getSelectedRange();
      expect(() => range.rowCount).toThrow("PropertyNotLoaded");
      expect(() => range.columnCount).toThrow("PropertyNotLoaded");
    });
  });
});
