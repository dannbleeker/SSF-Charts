import { describe, expect, it } from "vitest";
import { rawCellValue } from "../src/taskpane/cell-number";

describe("a date written with spaces needs its year in full", () => {
  it("reads three numbers with spaces as a date only with a four-digit year", () => {
    for (const t of ["1 23 456", "10 12 345", "8 8 888", "10 20 30", "12 12 12"]) {
      expect(rawCellValue(t).date, t).toBe(false);
    }
    for (const t of ["15 01 2026", "1 15 2026"]) expect(rawCellValue(t).date, t).toBe(true);
  });

  it("keeps a two-digit year for the other separators", () => {
    for (const t of ["01/15/26", "15. 1. 2026", "15.01.2026"]) expect(rawCellValue(t).date, t).toBe(true);
  });
});
