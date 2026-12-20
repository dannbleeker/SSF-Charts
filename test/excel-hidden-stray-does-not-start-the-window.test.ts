// @vitest-environment jsdom
/**
 * A stray cell far above a table must not decide what is charted when it is hidden, and must not turn
 * "I stopped looking" into "there is nothing to chart" when it is not. The used range counts hidden
 * cells, so a stray one in a hidden column or row made the data's box start at it; the window then
 * read a chart's height from there, saw nothing visible, and gave up before the table.
 */
import { beforeAll, describe, expect, it } from "vitest";
import { generate, installExcel, key, sheet, table } from "./helpers/excel-fake-sheet";

beforeAll(installExcel);

const TOP = 1720;
const STRAY_ROW = 312;
const STRAY_COL = 9;

/** A 6-series-wide table at row 1720 of a 2141-row selection, one stray cell above it. */
async function read(hide: "col" | "row" | "none") {
  sheet.reset();
  table(TOP, 6, 12, 4);
  sheet.cells.set(key(STRAY_ROW, STRAY_COL), "stray");
  if (hide === "col") sheet.hiddenCols.add(STRAY_COL);
  if (hide === "row") sheet.hiddenRows.add(STRAY_ROW);
  return generate({ r0: 2, c0: 2, rows: 2141, cols: 16 });
}

describe("a stray cell far above a table", () => {
  it("in a hidden column does not hide the table", async () => {
    const out = await read("col");
    expect(out.note).not.toMatch(/nothing to chart/);
    expect(out.cfg?.data.series).toHaveLength(12);
  });

  it("in a hidden row does not hide the table", async () => {
    const out = await read("row");
    expect(out.note).not.toMatch(/nothing to chart/);
    expect(out.cfg?.data.series).toHaveLength(12);
  });

  it("that shows says the window stopped, not that there is nothing to chart", async () => {
    const out = await read("none");
    expect(out.cfg).toBeUndefined();
    expect(out.note).toMatch(/Stopped reading early/);
    expect(out.note).not.toMatch(/nothing to chart in/);
  });
});
