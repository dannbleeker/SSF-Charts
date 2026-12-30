// @vitest-environment jsdom
/** A hidden helper column reaching further down than the table is nothing left out: no "Read only the first" sentence. */
import { beforeAll, describe, expect, it } from "vitest";
import { generate, installExcel, key, sheet, table } from "./helpers/excel-fake-sheet";

beforeAll(installExcel);

describe("rows past the window", () => {
  it("are not said to be unread when only a hidden column holds them", async () => {
    for (const sel of [{ r0: 0, c0: 0, rows: 900, cols: 6 }]) {
      sheet.reset();
      table(0, 0, 30, 3);
      for (let r = 1; r < 900; r++) sheet.cells.set(key(r, 5), r);
      sheet.hiddenCols.add(5);
      const out = await generate(sel);
      expect(out.cfg?.data.series).toHaveLength(30);
      expect(out.note).not.toMatch(/Read only the first|Stopped reading early/);
    }
  });
});
