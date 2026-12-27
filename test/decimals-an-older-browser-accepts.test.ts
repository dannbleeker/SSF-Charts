import { expect, it, vi } from "vitest";

/** The older browsers' limit, which this computer's engine no longer has: `decimals: 50` made every number throw there. */
it("a huge decimals count draws in a browser whose Intl stops at 20", async () => {
  const Real = Intl.NumberFormat;
  const older = function (locale?: string, options?: Intl.NumberFormatOptions) {
    if ((options?.maximumFractionDigits ?? 0) > 20) throw new RangeError("maximumFractionDigits value is out of range");
    return new Real(locale, options);
  };
  vi.stubGlobal("Intl", Object.assign(Object.create(Intl), { NumberFormat: older }));
  try {
    const { formatNumber, formatPercent } = await import("../src/core/format");
    expect(formatNumber(1.5, { decimals: 50 })).toBe("1.50000000000000000000");
    expect(formatPercent(0.5, 500)).toBe("50.00000000000000000000%");
  } finally {
    vi.unstubAllGlobals();
  }
});
