// @vitest-environment jsdom
import { beforeAll, describe, expect, it } from "vitest";
import { generate, installExcel, key, sheet } from "./helpers/excel-fake-sheet";

/**
 * Selecting only data rows (Nord 1 2 / Syd 3 4 / Øst 5 6), or only numbers, makes the first row the category
 * labels and the first column the series names. That is documented behaviour; what was missing is any word about it.
 * It is said when the label row's cells past the corner are all numbers a header would not hold (a year or a date
 * is a header), and an ordinary selection gets no new words.
 */
beforeAll(installExcel);
const fill = (rows: unknown[][]) => {
  sheet.reset();
  rows.forEach((row, r) => row.forEach((v, c) => sheet.cells.set(key(r, c), v)));
  return { r0: 0, c0: 0, rows: rows.length, cols: rows[0].length };
};
const NO_HEADER = /no header (row|column)/;

describe("a selection with no header row says so", () => {
  it("data rows: names the row that became the labels", async () => {
    const g = await generate(
      fill([
        ["Nord", 1, 2],
        ["Syd", 3, 4],
        ["Øst", 5, 6],
      ]),
    );
    expect(g.cfg).toBeDefined();
    expect(g.note).toContain(
      "The selection has no header row: its first row (Nord, 1, 2) was used as the category labels",
    );
    expect(g.note).toContain("select the header row too");
    expect(g.note).toMatch(/Paste into SSF Charts/);
  });
  it("only numbers", async () => {
    const g = await generate(
      fill([
        [1, 2, 3],
        [4, 5, 6],
        [7, 8, 9],
      ]),
    );
    expect(g.note).toContain("its first row (1, 2, 3) was used as the category labels");
  });
  it("transposed, it is the first column that became the labels", async () => {
    const g = await generate(
      fill([
        ["Nord", 3, 4],
        [1, 5, 6],
        [2, 7, 8],
      ]),
      true,
    );
    expect(g.note).toContain("The selection has no header column: its first column (Nord, 1, 2)");
  });
  it("a corner cell of 32,767 characters is cut in the note, not shown whole", async () => {
    const g = await generate(
      fill([
        ["x".repeat(32767), 1, 2],
        ["Syd", 3, 4],
      ]),
    );
    expect(g.note).toContain("The selection has no header row: its first row (");
    expect(g.note.length).toBeLessThan(1000);
    expect(g.note).toContain("…");
  });
  it("a long row is cut short in the note", async () => {
    const g = await generate(
      fill([
        ["a", 1, 2, 3, 4, 5, 6, 7],
        ["b", 1, 2, 3, 4, 5, 6, 7],
      ]),
    );
    expect(g.note).toContain("(a, 1, 2, 3, 4, 5, …)");
  });
});

describe("an ordinary selection gets no new words", () => {
  const plain = "Generated from";
  it("a header row of words", async () => {
    const g = await generate(
      fill([
        ["", "Q1", "Q2"],
        ["Nord", 1, 2],
        ["Syd", 3, 4],
      ]),
    );
    expect(g.note).not.toMatch(NO_HEADER);
    expect(g.note.startsWith(plain)).toBe(true);
  });
  it("a header row of years", async () => {
    const g = await generate(
      fill([
        ["", 2023, 2024],
        ["Nord", 1, 2],
        ["Syd", 3, 4],
      ]),
    );
    expect(g.note).not.toMatch(NO_HEADER);
  });
  it("a header row of dates", async () => {
    const rows = fill([
      ["", 45292, 45323],
      ["Nord", 1, 2],
      ["Syd", 3, 4],
    ]);
    sheet.formats.set(key(0, 1), "yyyy-mm-dd");
    sheet.formats.set(key(0, 2), "yyyy-mm-dd");
    const g = await generate(rows);
    expect(g.note).not.toMatch(NO_HEADER);
  });
  it("the same numbers with no date format are quantities, and are said", async () => {
    const g = await generate(
      fill([
        ["", 45292, 45323],
        ["Nord", 1, 2],
      ]),
    );
    expect(g.note).toMatch(NO_HEADER);
  });
  it("a header row that mixes a year with a quantity is not judged", async () => {
    const g = await generate(
      fill([
        ["", 2023, 5],
        ["Nord", 1, 2],
      ]),
    );
    expect(g.note).not.toMatch(NO_HEADER);
  });
  it("a header row with a word among its numbers", async () => {
    const g = await generate(
      fill([
        ["", 1, "Total"],
        ["Nord", 1, 2],
      ]),
    );
    expect(g.note).not.toMatch(NO_HEADER);
  });
  it("transposed, with the header down the first column", async () => {
    const g = await generate(
      fill([
        ["", "Nord", "Syd"],
        ["Q1", 1, 2],
        ["Q2", 3, 4],
      ]),
      true,
    );
    expect(g.note).not.toMatch(NO_HEADER);
  });
  it("a selection led by blank rows and columns is judged by its real first row", async () => {
    const g = await generate(fill([[], ["", "", "", "Q1"], ["", "", "Nord", 1]]));
    expect(g.note).not.toMatch(NO_HEADER);
  });
});
