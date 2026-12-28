import { describe, expect, it } from "vitest";
import { formatNumber } from "../src/core/format";
import { DECIMAL_DIGIT_ZEROS, latinNumerals } from "../src/core/native-digits";
import { typedNumber } from "../src/taskpane/cell-number";

/**
 * formatNumber prints native digits in several locales (bn-BD, mr-IN, ne-NP, my-MM, ...),
 * and the datasheet reads only what the chart prints, so every Unicode decimal digit
 * (general category Nd) must be read as its value, not just the two Arabic blocks.
 */
describe("the datasheet reads native digits of every script", () => {
  it("reads what formatNumber prints in locales with their own digits", () => {
    for (const locale of ["bn-BD", "mr-IN", "ne-NP", "my-MM", "ar-EG", "fa-IR"]) {
      for (const v of [-1234.5, 0, 7, 98765.25]) {
        const s = formatNumber(v, { locale, decimals: 2 });
        expect(typedNumber(s, locale), `${locale} "${s}"`).toBe(v);
      }
    }
  });

  it("maps the digits the finder named, and leaves Latin input alone", () => {
    expect(latinNumerals("-১,২৩৪.৫")).toBe("-1,234.5");
    expect(latinNumerals("-१,२३४.५")).toBe("-1,234.5");
    expect(latinNumerals("-၁,၂၃၄.၅")).toBe("-1,234.5");
    expect(latinNumerals("Q3 -1,234.50 (12)")).toBe("Q3 -1,234.50 (12)");
    expect(typedNumber("-1,234.5")).toBe(-1234.5);
  });

  it("the zero table is exactly the Nd blocks of the BMP and SMP", () => {
    const zeros: number[] = [];
    let run = 0;
    for (let cp = 0; cp <= 0x1ffff + 1; cp++) {
      const nd = cp <= 0x1ffff && !(cp >= 0xd800 && cp <= 0xdfff) && /^\p{Nd}$/u.test(String.fromCodePoint(cp));
      if (nd) {
        if (run % 10 === 0) zeros.push(cp);
        run++;
      } else {
        expect(run % 10, `a block ending before U+${cp.toString(16)} is not whole tens`).toBe(0);
        run = 0;
      }
    }
    expect([...DECIMAL_DIGIT_ZEROS]).toEqual(zeros);
  });

  it("every Nd code point in the table's range reads as its offset in its block", () => {
    for (const zero of DECIMAL_DIGIT_ZEROS) {
      for (let v = 0; v < 10; v++) expect(latinNumerals(String.fromCodePoint(zero + v))).toBe(String(v));
    }
  });
});
