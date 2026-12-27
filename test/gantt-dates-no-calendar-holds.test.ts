import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { formatDay, formatDayRange, monthStarts } from "../src/core/format";
import type { ChartConfig } from "../src/core/types";

const gantt = (series: [string, (number | null)[]][], workdays = false) =>
  ({
    kind: "gantt",
    width: 640,
    height: 300,
    data: { dates: true, categories: ["a", "b"], series: series.map(([name, values]) => ({ name, values })) },
    gantt: { workdays },
  }) as unknown as ChartConfig;

/** Days apart, but so large that adding one day changes nothing: the walk over the days never ended, and the pane froze. */
it.each([
  [gantt([["Milestone", [1.7e18, null]]])],
  [
    gantt([
      ["Start", [1e16, 1e16]],
      ["End", [1e16, 1e16]],
    ]),
  ],
  [
    gantt(
      [
        ["Start", [9.1e15, 9.1e15]],
        ["End", [9.1e15 + 4, 9.1e15 + 8]],
      ],
      true,
    ),
  ],
])("a gantt whose dates are no dates is drawn, case %#", (cfg) => {
  expect(buildChart(cfg).nodes.length).toBeGreaterThan(3);
});

it("a plan with an open end (9999) has its years along the whole axis, and says which 99 it means", () => {
  const day = (iso: string) => Date.parse(iso) / 86400000;
  const { nodes } = buildChart(
    gantt([
      ["Start", [day("2025-01-01"), day("2025-06-01")]],
      ["End", [day("2025-03-01"), day("9999-12-31")]],
    ]),
  );
  const texts = nodes.flatMap((n) => (n.kind === "text" ? [n.text] : []));
  expect(texts).toContain("1 Jun 2025–31 Dec 9999");
  expect(texts.filter((t) => /^[2-9]\d{3}$/.test(t)).length).toBeGreaterThan(3);
});

it("a timeline of centuries has round years, in the first century too", () => {
  const day = (y: number, m = 0) => new Date(0).setUTCFullYear(y, m, 1) / 86400000;
  const years = (from: number, to: number, step: number) =>
    monthStarts(day(from), day(to), step * 12).map((d) => new Date(d * 86400000).getUTCFullYear());
  expect(years(2001, 2031, 10)).toEqual([2010, 2020, 2030]);
  expect(years(50, 300, 50)).toEqual([50, 100, 150, 200, 250, 300]);
  expect(formatDayRange(day(1500), day(1599))).toBe("1 Jan 1500–1 Jan 1599");
  expect(formatDay(day(1599), true)).toBe("Jan 1599");
  expect(formatDay(day(2026), true)).toBe("Jan 26");
  expect(formatDayRange(day(2025), day(2026))).toBe("1 Jan 25–1 Jan 26");
});
