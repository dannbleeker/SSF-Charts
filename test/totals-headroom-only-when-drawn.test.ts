import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sceneToSvg } from "../src/render/svg";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig, ChartKind, Decorations } from "../src/core/types";

/**
 * "Column totals" and "Grand total" reserve a band above the plot — but only a
 * kind that PRINTS them may take it. A 100% column, a line, an area, a box plot,
 * a violin, a candlestick and a waterfall print neither, and the box used to
 * shrink and shift their plot all the same, for nothing.
 */
function svgWith(kind: ChartKind, decorations: Partial<Decorations>, horizontal = false): string {
  const cfg: ChartConfig = { ...sampleConfig(kind), horizontal: horizontal || undefined };
  cfg.decorations = { ...cfg.decorations, ...decorations };
  return sceneToSvg(buildChart(cfg));
}

const PRINTS_NO_TOTALS: ChartKind[] = ["stacked100", "line", "area", "boxplot", "violin", "candlestick"];

describe("a box that prints nothing leaves the plot alone", () => {
  for (const kind of PRINTS_NO_TOTALS) {
    it(`${kind}: Column totals on/off is the same scene`, () => {
      expect(svgWith(kind, { totals: true }), `${kind} upright`).toBe(svgWith(kind, { totals: false }));
      expect(svgWith(kind, { totals: true }, true), `${kind} sideways`).toBe(svgWith(kind, { totals: false }, true));
    });
    it(`${kind}: Grand total on/off is the same scene`, () => {
      expect(svgWith(kind, { grandTotal: true })).toBe(svgWith(kind, { grandTotal: false }));
    });
  }
});

// A waterfall's "Column totals" shows or hides the labels of its total BARS, a real
// difference, so only its Grand total is here; its totals headroom is in
// waterfall-totals-toggle-identity.test.ts.
it("waterfall: Grand total on/off is the same scene", () => {
  expect(svgWith("waterfall", { grandTotal: true })).toBe(svgWith("waterfall", { grandTotal: false }));
});

describe("a kind that prints them still reserves the room", () => {
  for (const kind of ["stacked", "clustered", "combo"] as ChartKind[]) {
    it(`${kind}: Grand total changes the scene`, () => {
      expect(svgWith(kind, { grandTotal: true })).not.toBe(svgWith(kind, { grandTotal: false }));
    });
  }
  it("clustered: Column totals changes the scene", () => {
    expect(svgWith("clustered", { totals: true })).not.toBe(svgWith("clustered", { totals: false }));
  });
  it("line: a CAGR arrow still reserves its band", () => {
    const cagr = { from: 0, to: 2 };
    expect(svgWith("line", { cagr })).not.toBe(svgWith("line", {}));
  });
});
