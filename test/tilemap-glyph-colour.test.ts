import { describe, expect, it } from "vitest";
import { DEFAULT_SIZE, buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

/**
 * Glyph-mode mini bars are the series' marks, and the legend chip beside the
 * map is their key. The chip honoured `series.color`; the bars were painted
 * from the palette slot alone, so a map that recoloured its series showed a
 * key that matched nothing on the tiles.
 */
describe("tilemap glyph bars follow series.color like the legend chip", () => {
  const mk = (colors: [string | undefined, string | undefined]): ChartConfig => ({
    kind: "tilemap",
    ...DEFAULT_SIZE,
    map: "us",
    tilemap: { glyph: "bars" },
    data: {
      categories: ["CA", "TX", "NY"],
      series: [
        { name: "A", values: [1, 2, 3], ...(colors[0] ? { color: colors[0] } : {}) },
        { name: "B", values: [3, 2, 1], ...(colors[1] ? { color: colors[1] } : {}) },
      ],
    },
  });
  const byName = (cfg: ChartConfig, name: string) =>
    (buildChart(cfg).nodes.find((n) => n.name === name) as { fill?: string } | undefined)?.fill;

  it("paints each bar the colour of its chip", () => {
    const cfg = mk(["#ff0000", "#00ff00"]);
    for (const si of [0, 1]) {
      expect(byName(cfg, `legend-chip-${si}`)).toBe(["#ff0000", "#00ff00"][si]);
      expect(byName(cfg, `glyph-CA-${si}`)).toBe(byName(cfg, `legend-chip-${si}`));
    }
  });

  it("still takes the palette slot for a series with no colour of its own", () => {
    const cfg = mk([undefined, "#00ff00"]);
    expect(byName(cfg, "glyph-CA-0")).toBe(byName(cfg, "legend-chip-0"));
    expect(byName(cfg, "glyph-CA-1")).toBe("#00ff00");
  });
});
