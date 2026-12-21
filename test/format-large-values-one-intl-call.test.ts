import { describe, expect, it } from "vitest";
import { formatNumber } from "../src/core/format";

/**
 * `formatNumber` asked Intl three times for every value: once for |v|, once for zero (to see whether the
 * value prints as zero, so "-0" never shows) and once for the value. For |v| >= 1 the first two can never
 * agree, and for |v| >= 1e21 each is a digit string up to 400 characters (~6 us), so a chart of +-1e300
 * labels spent most of its build in formats whose answer was already known. Only a value under 1 can print
 * as zero, so only it is asked. The output for every other value is the one formatter's output, unchanged.
 */
const LOCALES = ["en-US", "de-DE", "ar-EG", "fa-IR", "hi-IN", "ja-JP", "sv-SE", "he-IL"];
const DECIMALS = [0, 1, 2, 6, 12];
const VALUES = [
  1, -1, 1.0000001, 1.5, 9.99, 10, 12345.678, -987654.321, 1e15, 1e20, 1e21, 1.5e21, 1e22, 1e100, -1e100, 7.31e250,
  1e300, -1e300, 1.7976931348623157e308, -1.2345678e300,
];

describe("formatNumber for a value of 1 or more", () => {
  it("asks Intl once, not three times", () => {
    let calls = 0;
    const proto = Intl.NumberFormat.prototype;
    const original = Object.getOwnPropertyDescriptor(proto, "format")!;
    Object.defineProperty(proto, "format", {
      ...original,
      get(this: Intl.NumberFormat) {
        calls++;
        return original.get!.call(this);
      },
    });
    try {
      for (const v of [1, 57.5, 1e21, 1e300, -1e300]) {
        calls = 0;
        formatNumber(v, { decimals: 0 });
        expect(calls, String(v)).toBe(1);
      }
      calls = 0;
      formatNumber(0.4, { decimals: 0 });
      expect(calls, "a value under 1 still asks whether it prints as zero").toBe(3);
    } finally {
      Object.defineProperty(proto, "format", original);
    }
  });

  it("prints exactly what the formatter prints, in every locale, precision and grouping", () => {
    for (const locale of LOCALES)
      for (const decimals of DECIMALS)
        for (const grouping of [true, false])
          for (const v of VALUES) {
            const nf = new Intl.NumberFormat(locale, {
              minimumFractionDigits: decimals,
              maximumFractionDigits: decimals,
              ...(grouping ? {} : { useGrouping: false }),
            });
            // The premise of the skip: the value never prints as zero.
            expect(nf.format(Math.abs(v)) === nf.format(0), `${locale} ${decimals} ${v}`).toBe(false);
            expect(formatNumber(v, { locale, decimals, grouping }), `${locale} ${decimals} ${grouping} ${v}`).toBe(
              nf.format(v),
            );
          }
  });

  it("keeps the sign and the suffix", () => {
    expect(formatNumber(1e300, { decimals: 0, forceSign: true, suffix: " kr" })).toMatch(/^\+1,000,0.* kr$/);
    expect(formatNumber(-1e300, { decimals: 0, suffix: "%" })).toMatch(/^-1,000,0.*%$/);
  });
});
