import { describe, expect, it } from "vitest";
import { typedNumber } from "../src/taskpane/cell-number";

/**
 * A box that takes a number reads it in the chart's locale, and a locale's own grouping is part of that:
 * en-IN writes one lakh as 1,00,000 (a group of three, then groups of two).
 */
describe("typedNumber reads what the locale itself writes", () => {
  const LOCALES = [
    "en-US",
    "en-GB",
    "en-IN",
    "hi-IN",
    "de-DE",
    "de-CH",
    "fr-FR",
    "da-DK",
    "es-ES",
    "it-IT",
    "pt-BR",
    "ja-JP",
  ];
  const SAMPLES = [1234, 12345, 123456, 1234567, 12345678, 123456789, 1234.5, 100000.25, 1234567.875, -98765.5];
  for (const locale of LOCALES) {
    it(`${locale}: every number Intl writes with grouping reads back as itself`, () => {
      for (const n of SAMPLES) {
        const written = new Intl.NumberFormat(locale, { useGrouping: true, maximumFractionDigits: 3 }).format(n);
        expect(typedNumber(written, locale), `${locale} wrote ${JSON.stringify(written)}`).toBe(n);
      }
    });
  }
  it("en-IN: 1,00,000 is one lakh, with or without a decimal", () => {
    expect(typedNumber("1,00,000", "en-IN")).toBe(100000);
    expect(typedNumber("12,34,567", "en-IN")).toBe(1234567);
    expect(typedNumber("1,23,45,678.5", "en-IN")).toBe(12345678.5);
  });
  it("what is genuinely ambiguous or malformed stays NaN", () => {
    expect(typedNumber("1,00,000", "en-US")).toBeNaN(); // not US grouping
    expect(typedNumber("1,00,000", "de-DE")).toBeNaN();
    expect(typedNumber("1,0,000", "en-IN")).toBeNaN();
    expect(typedNumber("1,000,00", "en-IN")).toBeNaN();
    expect(typedNumber("01,00,000", "en-IN")).toBeNaN();
    expect(typedNumber("1,00,00", "en-IN")).toBeNaN();
    expect(typedNumber("1,00", "en-IN")).toBe(1); // still the decimal reading it always was
  });
});
