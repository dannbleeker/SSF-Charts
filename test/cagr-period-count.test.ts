import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { cagr, formatPercent, yearsBetween } from "../src/core/format";

// "p.a." is per year. The arrow used to count categories between its two ends, so
// a series of 2018, 2020, 2025 or a line on a real time axis was annualised over
// the wrong number of periods.
const caption = (
  kind: string,
  categories: string[],
  values: number[],
  pair = { from: 0, to: categories.length - 1 },
) => {
  const s: any = buildChart({
    kind,
    width: 600,
    height: 400,
    decorations: { cagr: pair },
    data: { categories, series: [{ name: "S", values }] },
  } as any);
  return s.nodes.find((x: any) => x.name === "cagr-label")?.text as string | undefined;
};
const pa = (rate: number) => `${formatPercent(rate, 1, true)} p.a.`;

describe("CAGR period count", () => {
  it("plain years use the difference of the years, on any chart kind", () => {
    const years = ["2018", "2020", "2025"];
    const v = [100, 121, 200];
    expect(caption("clustered", years, v)).toBe(pa(Math.pow(2, 1 / 7) - 1));
    expect(caption("line", years, v)).toBe(pa(Math.pow(2, 1 / 7) - 1));
  });

  it("a date-spaced line uses the elapsed time in years", () => {
    const dates = ["2023-01-01", "2024-01-01", "2026-01-01"];
    // three calendar years, exactly: not 1096 days over a mean year
    expect(caption("line", dates, [100, 110, 150])).toBe(pa(Math.pow(1.5, 1 / 3) - 1));
    // a span of 18 months is a year and a half
    expect(caption("line", ["2024-01-01", "2025-07-01"], [100, 121])).toBe(pa(Math.pow(1.21, 1 / 1.5) - 1));
  });

  it("exactly one calendar year is one period, leap year or not", () => {
    expect(caption("line", ["2019-01-01", "2020-01-01"], [100, 200])).toBe("+100.0% p.a.");
    expect(caption("line", ["2020-01-01", "2021-01-01"], [100, 200])).toBe("+100.0% p.a.");
    expect(caption("line", ["2023-01", "2024-01"], [100, 200])).toBe("+100.0% p.a.");
    expect(caption("line", ["2022-12-31", "2023-12-31"], [100, 110])).toBe("+10.0% p.a.");
    expect(caption("line", ["2020-02-29", "2021-02-28"], [100, 200])).toBe("+100.0% p.a.");
  });

  it("a span under a year is not annualised by date: it counts the categories", () => {
    // 7 days, 100 -> 200 printed +509,322,191,119,070,900.0% p.a.
    expect(caption("line", ["2024-01-01", "2024-01-08"], [100, 200])).toBe("+100.0% p.a.");
    // 1 day, 100 -> 1000 printed " p.a." with no number at all
    expect(caption("line", ["2024-01-01", "2024-01-02"], [100, 1000])).toBe("+900.0% p.a.");
    expect(caption("line", ["2024-01-01", "2024-07-01"], [100, 121])).toBe("+21.0% p.a.");
  });

  it("never prints a rate that is not a finite number", () => {
    expect(cagr(100, 1e300, 1e-300)).toBeNull();
    expect(cagr(1e-300, 1e300, 1e-3)).toBeNull();
    expect(caption("clustered", ["a", "b"], [1e-300, 1e300])).toBe("CAGR n/a");
  });

  it("four-digit labels are years only where they are plausible, increasing years", () => {
    // 1000/1500/2000 are not calendar years: three steps apart, not 1000 years
    expect(caption("clustered", ["1000", "1500", "2000"], [100, 150, 400])).toBe(pa(Math.sqrt(4) - 1));
    expect(yearsBetween(["1000", "1500", "2000"], 0, 2, false, undefined)).toBeNull();
    expect(yearsBetween(["1799", "1800"], 0, 1, false, undefined)).toBeNull();
    expect(yearsBetween(["2200", "2201"], 0, 1, false, undefined)).toBeNull();
    expect(yearsBetween(["1800", "2200"], 0, 1, false, undefined)).toBe(400);
  });

  it("anything else counts the steps between the two categories", () => {
    expect(caption("clustered", ["a", "b", "c"], [100, 110, 150])).toBe(pa(Math.sqrt(1.5) - 1));
    // dates on a column chart are not on a time axis, so they stay steps
    expect(caption("clustered", ["2023-01-01", "2024-01-01", "2026-01-01"], [100, 110, 150])).toBe(
      pa(Math.sqrt(1.5) - 1),
    );
    // years that do not increase are not a time axis either
    expect(caption("clustered", ["2020", "2019", "2021"], [100, 110, 150])).toBe(pa(Math.sqrt(1.5) - 1));
  });

  it("reads the pair left to right whichever way it was written", () => {
    const years = ["2018", "2020", "2025"];
    expect(caption("clustered", years, [100, 121, 200], { from: 2, to: 0 })).toBe(
      caption("clustered", years, [100, 121, 200], { from: 0, to: 2 }),
    );
  });

  it("yearsBetween says null where the categories name no years", () => {
    expect(yearsBetween(["a", "b"], 0, 1, true, undefined)).toBeNull();
    expect(yearsBetween(["2020", "2025"], 0, 1, false, undefined)).toBe(5);
    expect(yearsBetween(["2020", "2025"], 1, 0, false, undefined)).toBeNull();
  });
});
