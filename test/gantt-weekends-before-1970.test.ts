import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { isoWeekday, weekStarts } from "../src/core/format";
import type { ChartConfig } from "../src/core/types";

it("the weekday of an epoch day, before and after 1970, whole or not", () => {
  for (let day = -30_000; day <= 30_000; day += 13) {
    const iso = new Date(day * 86_400_000).getUTCDay() || 7;
    expect(isoWeekday(day), String(day)).toBe(iso);
    expect(isoWeekday(day + 0.5), String(day)).toBe(iso);
    expect(isoWeekday(weekStarts(day, day + 6)[0]), String(day)).toBe(1);
    // A plan that starts at noon has its weeks drawn from midnight, where its weekends end.
    expect(weekStarts(day + 0.5, day + 30)[0], String(day)).toSatisfy(Number.isInteger);
  }
});

/** The remainder of a negative day is negative, so no day before 1970 was a Saturday. */
it("a plan before 1970 and one that starts at noon shade their weekends", () => {
  const weekends = (from: number) =>
    buildChart({
      kind: "gantt",
      width: 600,
      height: 300,
      data: {
        dates: true,
        categories: ["A", "B"],
        series: [
          { name: "Start", values: [from, from + 7] },
          { name: "End", values: [from + 10, from + 30] },
        ],
      },
    } as ChartConfig).nodes.filter((n) => n.name?.startsWith("weekend-")).length;
  expect(weekends(20_000)).toBeGreaterThan(3);
  for (const from of [-700, -7000, -20_000, 20_000.5]) expect(weekends(from), String(from)).toBeGreaterThan(3);
});
