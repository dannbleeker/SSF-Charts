import { describe, expect, it } from "vitest";
import { fromEuropeanNumber, looksEuropean, typedDecimal } from "../src/taskpane/cell-number";

const block = (...cells: string[]): string[][] => cells.map((c) => [c]);

/** Two or more dot groups ("1.234.567") can only be a grouped number: evidence, where one group ("1.234") is not. */
describe("two dot groups are European evidence", () => {
  it.each([
    "1.234.567",
    "-1.234.567",
    "+1.234.567",
    "€ 1.234.567",
    "1.234.567 €",
    "1.234.567%",
    "(1.234.567)",
    "Rp 1.234.568",
    "1.234.568 kr.",
    "1.234.567.890",
  ])("%s", (cell) => expect(looksEuropean(block(cell, "987"))).toBe(true));
  it("a whole-number table from a dot locale converts, 987.654 included", () => {
    const grid = block("1.234.567", "987.654");
    expect(looksEuropean(grid)).toBe(true);
    expect(fromEuropeanNumber("987.654")).toBe("987654");
  });
  it("one group stays ambiguous", () => {
    expect(looksEuropean(block("1.234", "2.500"))).toBe(false);
  });
  it("what is no grouped number gives no evidence", () => {
    for (const cell of ["01.02.2024", "1.2.2024", "192.168.100.200", "0.500.500", "1.23.456"])
      expect(looksEuropean(block(cell)), cell).toBe(false);
  });
  it("American evidence still wins", () => {
    expect(looksEuropean(block("1.234.567", "1,234"))).toBe(false);
    expect(looksEuropean(block("1.234.567", "987.5"))).toBe(false);
  });
  it("a lone typed 1.234.567 is read as the number", () => {
    expect(typedDecimal("1.234.567", 1, 1)).toBe("1234567");
    expect(typedDecimal("1.234", 1, 1)).toBeNull();
    expect(typedDecimal("1.234.567", 0, 1)).toBeNull();
  });
});
