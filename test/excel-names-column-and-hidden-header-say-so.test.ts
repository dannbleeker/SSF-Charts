// @vitest-environment jsdom
import { beforeAll, describe, expect, it } from "vitest";
import { generate, installExcel, key, sheet } from "./helpers/excel-fake-sheet";

beforeAll(installExcel);
const fill = (rows: unknown[][]) => {
  sheet.reset();
  rows.forEach((row, r) => row.forEach((v, c) => sheet.cells.set(key(r, c), v)));
  return { r0: 0, c0: 0, rows: rows.length, cols: rows[0].length };
};
const NAMES = /no names (column|row)/;

describe("a first column of quantities taken as the series names says so", () => {
  it("numbers in the names column, under a header row of words", async () => {
    const g = await generate(
      fill([
        ["", "Q1", "Q2"],
        [10, 1, 2],
        [20, 3, 4],
      ]),
    );
    expect(g.note).toContain(
      "The selection has no names column: its first column (10, 20) was used as the series names. If that column holds data, select the names column too.",
    );
  });
  it("transposed, it is the first row", async () => {
    const g = await generate(
      fill([
        ["", 10, 20],
        ["Q1", 1, 2],
        ["Q2", 3, 4],
      ]),
      true,
    );
    expect(g.note).toContain("The selection has no names row: its first row (10, 20) was used as the series names.");
  });
  it("years are names, and so are words: nothing is said", async () => {
    for (const rows of [
      [
        ["", "Q1", "Q2"],
        [2023, 1, 2],
        [2024, 3, 4],
      ],
      [
        ["", "Q1", "Q2"],
        ["Nord", 1, 2],
        ["Syd", 3, 4],
      ],
    ]) {
      const g = await generate(fill(rows));
      expect(g.note).not.toMatch(NAMES);
    }
  });
  it("an empty names column says nothing", async () => {
    const g = await generate(
      fill([
        ["", "Q1", "Q2"],
        ["", 1, 2],
        ["", 3, 4],
      ]),
    );
    expect(g.note).not.toMatch(NAMES);
  });
});

describe("a hidden header row is said to be hidden", () => {
  it("every data row hidden: 'nothing to chart' says how many rows it left out", async () => {
    const sel = fill([
      ["", "Q1", "Q2"],
      ["Nord", 1, 2],
      ["Syd", 3, 4],
    ]);
    sheet.hiddenRows.add(1).add(2);
    expect((await generate(sel)).note).toContain("(left out: 2 hidden or filtered-out rows)");
  });
  it("row 1 hidden: the note says to unhide it", async () => {
    const sel = fill([
      ["", "Q1", "Q2"],
      ["Nord", 1, 2],
      ["Syd", 3, 4],
    ]);
    sheet.hiddenRows.add(0);
    // The header row is hidden, so the first visible row (Nord, 1, 2) became the labels.
    const g = await generate(sel);
    expect(g.note).toContain("is hidden");
    expect(g.note).toContain("unhide");
    expect(g.note).not.toContain("select the header row too");
  });
  it("a hidden names column is said to be hidden, and to unhide it", async () => {
    const sel = fill([
      ["", "Q1", "Q2"],
      ["Nord", 10, 20],
      ["Syd", 30, 40],
    ]);
    sheet.hiddenCols.add(0);
    const g = await generate(sel);
    expect(g.note).toMatch(NAMES);
    expect(g.note).toContain("is hidden");
    expect(g.note).toContain("unhide the names column");
  });
  it("a visible header row keeps its sentence", async () => {
    const g = await generate(
      fill([
        ["Nord", 1, 2],
        ["Syd", 3, 4],
      ]),
    );
    expect(g.note).toContain("select the header row too");
    expect(g.note).not.toContain("unhide");
  });
});
