import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { drawsCalendar } from "../src/core/layout/heatmap";
import type { ChartConfig } from "../src/core/types";

/**
 * `01/03/2025` is in March where the day is written first. The locale of the chart settles it, and each reader of a date had to
 * remember to pass it: the Gantt did, and the calendar, a line's spacing and its growth rate did not.
 */
const numberFormat = { locale: "en-GB" };
const line = (categories: string[], extra: Partial<ChartConfig> = {}): ChartConfig => ({
  kind: "line",
  width: 480,
  height: 300,
  numberFormat,
  data: { categories, series: [{ name: "S", values: [100, 120, 200] }] },
  decorations: { cagr: { from: 0, to: 2 } },
  ...extra,
});
const growth = (cfg: ChartConfig) =>
  buildChart(cfg).nodes.flatMap((n) => (n.kind === "text" && n.name === "cagr-label" ? [n.text] : []));
const slashes = ["01/03/2024", "01/03/2025", "01/03/2027"];
const iso = ["2024-03-01", "2025-03-01", "2027-03-01"];

describe("a day-first date as a category", () => {
  it("is spaced by time on a line, and counts its years", () => {
    const points = (cfg: ChartConfig) =>
      buildChart(cfg).nodes.flatMap((n) => (n.kind === "line" && /^line-/.test(n.name ?? "") ? [[n.x1, n.x2]] : []));
    expect(growth(line(slashes))).toEqual(growth(line(iso)));
    expect(growth(line(slashes))[0]).toContain("26.0%");
    expect(points(line(slashes))).toEqual(points(line(iso)));
    // Nothing settles it without a locale that writes the day first.
    expect(growth(line(slashes, { numberFormat: { locale: "en-US" } }))[0]).toContain("41.4%");
  });

  it("counts its years on a sorted line too", () => {
    expect(growth(line(slashes, { categorySort: "descending" }))).toEqual(
      growth(line(iso, { categorySort: "descending" })),
    );
  });

  it("makes a calendar", () => {
    const categories = Array.from({ length: 28 }, (_, i) => `${String(i + 1).padStart(2, "0")}/01/2026`);
    const cfg: ChartConfig = {
      kind: "heatmap",
      width: 480,
      height: 300,
      numberFormat,
      heatmap: { calendar: true },
      data: { categories, series: [{ name: "S", values: categories.map((_, i) => i) }] },
    };
    expect(drawsCalendar(cfg)).toBe(true);
    expect(drawsCalendar({ ...cfg, numberFormat: undefined })).toBe(false);
  });
});
