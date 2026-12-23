// @vitest-environment jsdom
import { beforeAll, describe, expect, it } from "vitest";
import { generate, installExcel, key, sheet } from "./helpers/excel-fake-sheet";

/**
 * A header row of plain numbers shown as percent (10%, 20%, 30%) is the top of a sensitivity table, not a data row with its
 * header left out, so the "no header row" sentence must not say it was eaten as labels. A row of shares that adds up to a
 * whole (40%, 35%, 25%) still is data, and still gets the sentence.
 */
beforeAll(installExcel);
const NO_HEADER = /no header (row|column)/;
const fill = (rows: unknown[][], percent: number[]) => {
  sheet.reset();
  rows.forEach((row, r) => row.forEach((v, c) => sheet.cells.set(key(r, c), v)));
  for (const c of percent) sheet.formats.set(key(0, c), "0%");
  return { r0: 0, c0: 0, rows: rows.length, cols: rows[0].length };
};

describe("a header row of percents (nit 16)", () => {
  it("10%, 20%, 30% across the top is a header: no 'no header row' sentence", async () => {
    const g = await generate(
      fill(
        [
          ["Rate", 0.1, 0.2, 0.3],
          ["Nord", 1, 2, 3],
          ["Syd", 4, 5, 6],
        ],
        [1, 2, 3],
      ),
    );
    expect(g.cfg).toBeDefined();
    expect(g.note).not.toMatch(NO_HEADER);
    expect(g.cfg!.data.categories).toHaveLength(3);
  });

  it("transposed, the same percents down the first column are a header column", async () => {
    sheet.reset();
    const rows: unknown[][] = [
      ["Rate", "Nord", "Syd"],
      [0.1, 1, 4],
      [0.2, 2, 5],
    ];
    rows.forEach((row, r) => row.forEach((v, c) => sheet.cells.set(key(r, c), v)));
    sheet.formats.set(key(1, 0), "0%");
    sheet.formats.set(key(2, 0), "0%");
    const g = await generate({ r0: 0, c0: 0, rows: 3, cols: 3 }, true);
    expect(g.note).not.toMatch(NO_HEADER);
  });

  it("CONTROL: shares that add up to a whole are data, and are still said", async () => {
    const g = await generate(
      fill(
        [
          ["Nord", 0.4, 0.35, 0.25],
          ["Syd", 4, 5, 6],
        ],
        [1, 2, 3],
      ),
    );
    expect(g.note).toMatch(NO_HEADER);
  });

  it("CONTROL: the same numbers with no percent format are quantities, and are said", async () => {
    const g = await generate(
      fill(
        [
          ["Rate", 0.1, 0.2, 0.3],
          ["Nord", 1, 2, 3],
        ],
        [],
      ),
    );
    expect(g.note).toMatch(NO_HEADER);
  });

  it("CONTROL: one percent among plain numbers is not a percent row, so it is still said", async () => {
    const g = await generate(
      fill(
        [
          ["Rate", 0.1, 7],
          ["Nord", 1, 2],
        ],
        [1],
      ),
    );
    expect(g.note).toMatch(NO_HEADER);
  });
});
