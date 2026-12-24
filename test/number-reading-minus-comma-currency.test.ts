import { describe, expect, it } from "vitest";
import { readEuropeanText } from "../src/excel/cell-text";
import { ISO_CURRENCY_CODES } from "../src/taskpane/currency-codes";
import { fromEuropeanNumber, looksEuropean, typedDecimal } from "../src/taskpane/cell-number";
import { sheetToData } from "../src/taskpane/sheet-model";

/** The number a data cell holds, read by the sheet itself. */
const read = (t: string) =>
  sheetToData({
    cells: [
      ["", "X"],
      ["Row", t],
    ],
  }).series[0].values[0];

/** A pasted block, rewritten as the pane's paste rewrites it, then read. */
const pasted = (cells: string[]) => {
  const grid = cells.map((c) => [c]);
  return (looksEuropean(grid) ? grid.map(([c]) => fromEuropeanNumber(c)) : cells).map(read);
};

describe("a decimal comma with no digit before it (nit 10)", () => {
  it("typed: ',5' is 0.5, as '0,5' is", () => {
    expect(typedDecimal(",5", 1, 1)).toBe("0.5");
    expect(typedDecimal("-,75", 1, 1)).toBe("-0.75");
    expect(typedDecimal("0,5", 1, 1)).toBe("0.5");
  });
  it("pasted: the block is read as European and ',5' becomes 0.5", () => {
    expect(pasted([",5", "1,25", "3"])).toEqual([0.5, 1.25, 3]);
    expect(pasted(["€ ,5", "€ 1,25"])).toEqual([0.5, 1.25]);
    expect(pasted(["12,5%", ",5%"])).toEqual([12.5, 0.5]);
  });
  it("an Excel selection of text cells is read the same way", () => {
    const values = [
      ["", "A"],
      ["x", ",5"],
      ["y", "1,25"],
    ];
    const cells = values.map((r) => r.map(String));
    expect(readEuropeanText(values, cells)).toEqual([
      ["", "A"],
      ["x", "0.5"],
      ["y", "1.25"],
    ]);
  });
  it("CONTROL: an American block keeps its meaning, and a bare comma or a text cell is untouched", () => {
    expect(pasted(["1,234", "5,678", "0.5"])).toEqual([1234, 5678, 0.5]);
    for (const t of [",", ",,5", "a,5", "5,", ",5,5", "text, 5"]) expect(typedDecimal(t, 1, 1), t).toBeNull();
    expect(typedDecimal(",5", 0, 1)).toBeNull(); // a label
  });
});

describe("an en dash or a true minus before a number is a minus (nit 11)", () => {
  it("reads every dash a word processor or a locale puts there", () => {
    for (const [t, n] of [
      ["−300", -300],
      ["–300", -300],
      ["‒300", -300],
      ["﹣300", -300],
      ["－300", -300],
      ["–1,234", -1234],
      ["–12%", -12],
      ["€ –5", -5],
      ["–€5", -5],
      ["–5 kr.", -5],
    ] as const)
      expect(read(t), t).toBe(n);
  });
  it("a European paste with a dash keeps the sign through the rewrite", () => {
    expect(pasted(["–1.234,50", "987,5"])).toEqual([-1234.5, 987.5]);
  });
  it("CONTROL: the hyphen and the true minus read as before, and ranges and a doubled sign stay words", () => {
    expect(read("-300")).toBe(-300);
    expect(read("(300)")).toBe(-300);
    for (const t of ["2024–2025", "10–20", "5–", "––5", "–-5", "–(5)", "+–5"]) expect(read(t), t).toBeNull();
  });
});

describe("an ISO currency code reads like a currency sign (nit 12)", () => {
  it("reads the code before or after the number", () => {
    expect(read("DKK 5")).toBe(5);
    expect(read("5 DKK")).toBe(5);
    expect(read("USD 1,234")).toBe(1234);
    expect(read("–EUR 5")).toBe(-5);
    expect(read("(SEK 20)")).toBe(-20);
  });
  it("pasted 'DKK 1.234,50' is read as European, like 'kr. 1.234,50'", () => {
    expect(pasted(["DKK 1.234,50", "DKK 987,5"])).toEqual([1234.5, 987.5]);
    expect(pasted(["kr. 1.234,50", "kr. 987,5"])).toEqual([1234.5, 987.5]);
    expect(pasted(["1.234,50 DKK", "987,5 DKK"])).toEqual([1234.5, 987.5]);
  });
  it("an Excel selection reads it the same way", () => {
    const values = [
      ["", "A"],
      ["x", "DKK 1.234,50"],
      ["y", "DKK 987,5"],
    ];
    const cells = values.map((r) => r.map(String));
    expect(readEuropeanText(values, cells)[1][1]).toBe("DKK 1234.50");
  });
  it("the list is the runtime's own, so a new code is a red test and not a gap", () => {
    expect([...ISO_CURRENCY_CODES].sort()).toEqual(
      [...(Intl as unknown as { supportedValuesOf(key: string): string[] }).supportedValuesOf("currency")].sort(),
    );
  });
  it("a code that is also a word is a currency in capitals only: 'TOP 10' reads as 10, 'Top 10' stays a word", () => {
    expect(read("TOP 10")).toBe(10);
    expect(read("TRY 12")).toBe(12);
    for (const t of ["Top 10", "top 10", "Try 12"]) expect(read(t), t).toBeNull();
  });
  it("CONTROL: words, lower case, a bare letter and a code with no number are not a currency", () => {
    for (const t of ["abc 5", "Total 5", "dkk 5", "Dkk 5", "R 5", "DKK", "DKK DKK 5", "DKK 5 USD", "XYZ 5", "5 abc"])
      expect(read(t), t).toBeNull();
  });
});
