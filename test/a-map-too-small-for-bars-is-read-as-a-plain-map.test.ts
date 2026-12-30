import { describe, expect, it } from "vitest";
import { describeChart } from "../src/core/chart";
import { drawnSeries } from "../src/core/describe-series";
import { tilemapDrawsBars, tilemapRepeated } from "../src/core/layout/tilemap";
import type { ChartConfig } from "../src/core/types";

/** A glyph map too small for bars draws the first series as a plain map, and was still described and coloured as three. */
const cfg = (width: number, height: number): ChartConfig => ({
  kind: "tilemap",
  width,
  height,
  map: "us",
  tilemap: { glyph: "bars" },
  data: {
    categories: ["CA", "TX", "NY", "CA"],
    series: [
      { name: "A", values: [1, 2, 3, null] },
      { name: "B", values: [4, 5, 6, 7] },
      { name: "C", values: [7, 8, 9, 1] },
    ],
  },
});

describe("a map too small for bars", () => {
  it("reads as one series everywhere", () => {
    const small = cfg(200, 130);
    expect(tilemapDrawsBars(small)).toBe(false);
    expect(drawnSeries(small).map((s) => s.name)).toEqual(["A"]);
    expect(describeChart(small)).not.toMatch(/3 data series/);
  });

  it("reads as all of them where the bars are drawn", () => {
    const large = cfg(900, 600);
    expect(tilemapDrawsBars(large)).toBe(true);
    expect(drawnSeries(large)).toHaveLength(3);
    expect(tilemapRepeated(large)).toEqual(["CA"]);
  });
});
