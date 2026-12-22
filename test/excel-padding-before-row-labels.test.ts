import { describe, expect, it } from "vitest";
import { leadingBlank } from "../src/excel/cell-text";

/**
 * Numbers in the first column after a blank run are either DATA of an unnamed table (a header sits
 * above them: "Q1") or ROW LABELS (years, date serials: the cell above is the blank corner). In the
 * second case the blank run is padding and is cut whole; keeping one of it made a blank category.
 */
describe("a blank padding column in front of numeric row labels", () => {
  it("years as row labels under a blank corner: the padding is cut", () => {
    expect(
      leadingBlank([
        ["", "", "Sales", "Cost"],
        ["", 2020, 5, 6],
        ["", 2021, 7, 8],
      ]),
    ).toEqual({ rows: 0, cols: 1 });
  });

  it("date serials as row labels are the same as years", () => {
    expect(
      leadingBlank([
        ["", "", "Sales"],
        ["", 44197, 5],
        ["", 44228, 7],
      ]),
    ).toEqual({ rows: 0, cols: 1 });
  });

  it("two padding columns before a numeric name column are both cut", () => {
    expect(
      leadingBlank([
        ["", "", "", "Sales", "Cost"],
        ["", "", 2020, 5, 6],
        ["", "", 2021, 7, 8],
      ]),
    ).toEqual({ rows: 0, cols: 2 });
  });

  it("an unnamed table (header above the numbers) still keeps its blank name column", () => {
    expect(
      leadingBlank([
        ["", "Q1", "Q2"],
        ["", 5, 6],
        ["", 7, 8],
      ]),
    ).toEqual({ rows: 0, cols: 0 });
  });

  it("leading blank rows are cut whole and the rule reads the first non-blank row", () => {
    expect(
      leadingBlank([
        ["", "", "", ""],
        ["", "", "Sales", "Cost"],
        ["", 2020, 5, 6],
      ]),
    ).toEqual({ rows: 1, cols: 1 });
    expect(
      leadingBlank([
        ["", "", ""],
        ["", "Q1", "Q2"],
        ["", 5, 6],
      ]),
    ).toEqual({ rows: 1, cols: 0 });
  });
});
