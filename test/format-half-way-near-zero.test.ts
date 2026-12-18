import { describe, expect, it } from "vitest";
import { formatNumber, formatPercent } from "../src/core/format";

// The "-0" guard used to ask `toFixed`, which rounds the binary value (5e-7 is a
// hair below the half-way point and gives "0.000000"), while the printed text
// comes from Intl, which rounds the shortest decimal ("0.000001"). The guard
// zeroed values the formatter would have printed as non-zero.
describe("a value that Intl rounds away from zero is not zeroed by the sign guard", () => {
  it("rounds half-way values the way Intl does", () => {
    expect(formatNumber(5e-7, { decimals: 6 })).toBe("0.000001");
    expect(formatNumber(0.0000015, { decimals: 6 })).toBe("0.000002");
    expect(formatNumber(-5e-7, { decimals: 6 })).toBe("-0.000001");
    expect(formatNumber(-5e-7, { decimals: 6, forceSign: true })).toBe("-0.000001");
    expect(formatNumber(5e-7, { decimals: 6, forceSign: true })).toBe("+0.000001");
  });

  it("percent follows the same rule", () => {
    expect(formatPercent(5e-9, 6)).toBe("0.000001%");
    expect(formatPercent(-5e-9, 6)).toBe("-0.000001%");
  });

  it("still never prints a negative zero", () => {
    for (const locale of ["en-US", "de-DE", "ar-EG", "fa-IR", "he-IL"]) {
      for (const v of [-0, -4e-7, -1e-12]) {
        for (const decimals of [0, 2, 6]) {
          const s = formatNumber(v, { decimals, locale });
          expect(s, `${locale} ${v} @${decimals}`).toBe(formatNumber(0, { decimals, locale }));
          const p = formatPercent(v / 100, decimals, false, locale);
          expect(p, `${locale} ${v}% @${decimals}`).toBe(formatPercent(0, decimals, false, locale));
        }
      }
    }
  });
});
