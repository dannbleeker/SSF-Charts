// @vitest-environment jsdom
import { beforeAll, describe, expect, it } from "vitest";
import { generate, installExcel, key, sheet } from "./helpers/excel-fake-sheet";

/**
 * A label read from Excel is held to what the engine keeps of one. `=REPT("x",32767)` is a legal cell
 * and 500 of them as headers were 16.4M characters of JSON from the pane, which the engine then cut to
 * 2000 each. Categories, series names and the title are cut at the Excel boundary, never through a
 * surrogate pair.
 */
/** What the engine keeps of a label (private to chart.ts, nit 19): the cap is read here as the length it leaves. */
const MAX_TEXT_CHARS = 2000;
beforeAll(installExcel);

describe("labels leave the Excel pane no longer than the engine keeps them", () => {
  it("500 headers and 2 series names of 32767 characters, and the title", async () => {
    sheet.reset();
    const big = "x".repeat(32767);
    for (let c = 0; c < 500; c++) sheet.cells.set(key(0, 1 + c), `${big}${c}`);
    for (let s = 0; s < 2; s++) {
      sheet.cells.set(key(1 + s, 0), big);
      for (let c = 0; c < 500; c++) sheet.cells.set(key(1 + s, 1 + c), c + s);
    }
    (document.getElementById("title") as HTMLInputElement).value = big;
    const { cfg } = await generate({ r0: 0, c0: 0, rows: 3, cols: 501 });
    const all = [...(cfg?.data.categories ?? []), ...(cfg?.data.series as { name: string }[]).map((s) => s.name)];
    expect(all.length).toBe(502);
    expect(Math.max(...all.map((s) => s.length))).toBeLessThanOrEqual(MAX_TEXT_CHARS);
    expect((cfg as unknown as { title: string }).title.length).toBeLessThanOrEqual(MAX_TEXT_CHARS);
    expect(JSON.stringify(cfg).length).toBeLessThan(600 * MAX_TEXT_CHARS);
    (document.getElementById("title") as HTMLInputElement).value = "";
  }, 60000);

  it("a cut never splits a surrogate pair, and a short label is untouched", async () => {
    sheet.reset();
    sheet.cells.set(key(0, 1), `${"x".repeat(MAX_TEXT_CHARS - 2)}\u{1F600}tail`);
    sheet.cells.set(key(0, 2), "Short");
    sheet.cells.set(key(1, 0), "S");
    sheet.cells.set(key(1, 1), 1);
    sheet.cells.set(key(1, 2), 2);
    const { cfg } = await generate({ r0: 0, c0: 0, rows: 2, cols: 3 });
    const [long, short] = cfg!.data.categories;
    expect(long.length).toBeLessThanOrEqual(MAX_TEXT_CHARS);
    expect(long.endsWith("…")).toBe(true);
    expect(/[\ud800-\udbff]…$/.test(long)).toBe(false);
    expect(short).toBe("Short");
  });
});
