import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { parseDateToken } from "../src/core/format";

/** A line chart spaces date categories by time; ratios and fractions were read as the years 100, 200, ... and as days of 2001. */
const gaps = (categories: string[]) => {
  const { nodes } = buildChart({
    kind: "line",
    width: 600,
    height: 300,
    data: { categories, series: [{ name: "s", values: [1, 2, 3, 4] }] },
  });
  const x = nodes.flatMap((n) => (n.kind === "rect" && n.name?.startsWith("marker-0-") ? [n.x] : []));
  return x.slice(1).map((v, i) => Math.round(v - x[i]));
};

it("ratios and fractions stand evenly", () => {
  const even = gaps(["a", "b", "c", "d"]);
  expect(even).toHaveLength(3);
  expect(gaps(["1:100", "1:200", "1:500", "1:1000"])).toEqual(even);
  expect(gaps(["1/2", "2/2", "5/2", "6/2"])).toEqual(even);
});

it("CONTROL: dates in digits are still dates", () => {
  const even = gaps(["a", "b", "c", "d"]);
  expect(gaps(["2026-01-01", "2026-01-02", "2026-02-01", "2026-06-01"])).not.toEqual(even);
  for (const t of ["2026/01/15", "15.01.2026", "15 01 2026", "2026-01-15 08:00", "2026-01-15, 08:00", "2026. 1. 15."])
    expect(parseDateToken(t), t).not.toBeNull();
});

it("the date-times a database and a log write are dates", () => {
  const day = parseDateToken("2026-01-15");
  for (const t of [
    "2026-01-15 08:00:00+02",
    "2026-01-15 08:00:00.123456-05",
    "2026-01-15 08:00 +02:00",
    "2026-01-15  08:00",
    "2026-01-15,08:00",
    "2026-01-15 08:00:00,123",
    "2026/01/15 08:00:00+02",
    "15.01.2026,08:00",
    "15.01.2026 08:00:00,123",
    "15.01.2026 08:00:00+02",
    "2026.01.15 08:00:00+02",
    "2026.01.15 08:00:00,123",
    "2026.01.15\t08:00:00,123",
    "2026/01/15 08:00:00,5",
    "15 Jan 2026 08:00:00,5",
    "Jan 15, 2026 08:00:00,5",
    "2026-01-15\t08:00",
    "2026/01/15\t08:00",
  ])
    expect(parseDateToken(t), t).toBe(day);
});
