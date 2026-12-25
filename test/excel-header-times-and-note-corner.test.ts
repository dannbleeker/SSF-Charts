// @vitest-environment jsdom
import { beforeAll, describe, expect, it } from "vitest";
import { generate, installExcel, key, sheet } from "./helpers/excel-fake-sheet";

beforeAll(installExcel);
const fill = (rows: unknown[][], formats: Record<string, string> = {}) => {
  sheet.reset();
  rows.forEach((row, r) => row.forEach((v, c) => sheet.cells.set(key(r, c), v)));
  for (const [k, f] of Object.entries(formats)) sheet.formats.set(k, f);
  return { r0: 0, c0: 0, rows: rows.length, cols: rows[0].length };
};

describe("a header of times of day is a header", () => {
  it.each(["h:mm", "hh:mm AM/PM", "[h]:mm", "h:mm:ss"])("a header row formatted %s says nothing", async (fmt) => {
    const g = await generate(
      fill(
        [
          ["", 0.375, 0.5, 0.625],
          ["Nord", 1, 2, 3],
          ["Syd", 4, 5, 6],
        ],
        { [key(0, 1)]: fmt, [key(0, 2)]: fmt, [key(0, 3)]: fmt },
      ),
    );
    expect(g.note).not.toMatch(/no header|no names/);
  });
  it("a names column of times says nothing either", async () => {
    const g = await generate(
      fill(
        [
          ["", "Q1", "Q2"],
          [0.375, 1, 2],
          [0.5, 3, 4],
        ],
        { [key(1, 0)]: "h:mm", [key(2, 0)]: "h:mm" },
      ),
    );
    expect(g.note).not.toMatch(/no names/);
  });
  it("CONTROL: the same numbers with no time format are quantities", async () => {
    const g = await generate(
      fill([
        ["Nord", 0.375, 0.5],
        ["Syd", 4, 5],
      ]),
    );
    expect(g.note).toContain("no header row");
  });
});

describe("the list of what was used leaves the corner out", () => {
  it("the names column: (10, 20), not (, 10, 20)", async () => {
    const g = await generate(
      fill([
        ["", "Q1", "Q2"],
        [10, 1, 2],
        [20, 3, 4],
      ]),
    );
    expect(g.note).toContain("its first column (10, 20) was used as the series names");
  });
  it("the header row: (1, 2), not (Nord, 1, 2)", async () => {
    const g = await generate(
      fill([
        ["Nord", 1, 2],
        ["Syd", 3, 4],
      ]),
    );
    expect(g.note).toContain("its first row (1, 2) was used as the category labels");
  });
  it("each value is shown as its cell and the chart show it, and blank cells are not listed", async () => {
    const at = fill(
      [
        ["Nord", 0.3, "", 0.7, ""],
        ["Syd", 3, 4, 5, 6],
      ],
      { [key(0, 1)]: "0.0%", [key(0, 3)]: "0.0%" },
    );
    sheet.texts.set(key(0, 1), "30.0%").set(key(0, 3), "70.0%");
    const g = await generate(at);
    expect(g.note).toContain("its first row (30.0%, 70.0%) was used as the category labels");
  });
  it("both sentences: 'the series names' is said once", async () => {
    const g = await generate(
      fill([
        ["ID", 1, 2],
        [101, 3, 4],
        [102, 5, 6],
      ]),
    );
    expect(g.note).toContain("no header row");
    expect(g.note).toContain("(101, 102)");
    expect(g.note.match(/series names/g)?.length).toBe(1);
  });
});
