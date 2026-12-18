import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { formatPercent, yearsBetween } from "../src/core/format";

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
    const days = (Date.UTC(2026, 0, 1) - Date.UTC(2023, 0, 1)) / 86400000;
    expect(caption("line", dates, [100, 110, 150])).toBe(pa(Math.pow(1.5, 365.2425 / days) - 1));
    // a half-year span is half a period, not one
    const half = caption("line", ["2024-01-01", "2024-07-01"], [100, 121]);
    expect(half).toBe(pa(Math.pow(1.21, 365.2425 / 182) - 1));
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
    expect(yearsBetween(["a", "b"], 0, 1, true)).toBeNull();
    expect(yearsBetween(["2020", "2025"], 0, 1, false)).toBe(5);
    expect(yearsBetween(["2020", "2025"], 1, 0, false)).toBeNull();
  });
});
