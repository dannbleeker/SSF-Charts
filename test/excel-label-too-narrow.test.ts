import { describe, expect, it } from "vitest";
import { cellText } from "../src/excel/cell-text";

/**
 * Excel's `Range.text` is what a cell SHOWS, and a numeric cell in a column too narrow for it
 * shows "####". `cellText` takes `shown` for every label (first row and column), so the header of
 * a chart became "########" while `value` and `numberFormat` held the real date or number.
 */
describe("a label cell whose column is too narrow to show it", () => {
  const label = { label: true, date1904: false };
  it("a date header comes through as its day, not as hashes", () => {
    expect(cellText(46027, "yyyy-mm-dd", "########", label)).toBe("2026-01-05");
  });
  it("a number header comes through as its number", () => {
    expect(cellText(1234567, "#,##0", "#########", label)).toBe("1234567");
  });
  it("a percent header comes through in percentage points, like a value cell", () => {
    expect(cellText(0.1, "0%", "###", label)).toBe("10");
  });
  it("keeps a label that merely contains a hash, and a hash run in a cell that holds text", () => {
    expect(cellText("Item #3", "General", "Item #3", label)).toBe("Item #3");
    expect(cellText("###", "General", "###", label)).toBe("###");
  });
  it("still uses the displayed text when it is real", () => {
    expect(cellText(1234567, "#,##0", "1,234,567", label)).toBe("1,234,567");
  });
});
