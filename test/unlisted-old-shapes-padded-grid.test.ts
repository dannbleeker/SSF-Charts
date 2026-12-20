import { describe, expect, it } from "vitest";
import { LEFT_BEHIND_ESTIMATE_LIMIT, LEFT_BEHIND_UNKNOWN, unlistedOldShapes } from "../src/render/parts-list-kept";

/**
 * THE COUNT OF AN UNLISTED CHART'S OTHER SHAPES SIZES THE PADDED GRID, NOT ONLY THE FILLED CELLS.
 *
 * `estimateNodeCount` prices a clustered, stacked or line chart by the cells that hold a value, but `normalizeData`
 * pads every series to the category count before the build lays anything out. A tag of 2,000 blank categories
 * and 256 series with one value is priced at about 28,000 nodes, under the limit, and its build is 512,000 cells. The build is not run for
 * it: the answer is "unknown", as for a grid the estimate itself refuses.
 */
const ask = (config: unknown) =>
  unlistedOldShapes({
    target: { slideId: "s", shapeId: "a" } as never,
    old: { type: "GeometricShape", fill: { type: "Solid" } } as never,
    config: { value: JSON.stringify(config) } as never,
  });

describe("the count of an unlisted chart's other shapes, over a padded grid", () => {
  it("answers unknown for a sparse grid whose filled cells are few but whose padded grid is far past the limit", () => {
    const cfg = {
      kind: "clustered",
      data: {
        categories: Array.from({ length: 2000 }, () => ""),
        series: Array.from({ length: 256 }, (_, i) => ({ values: i === 0 ? [5] : [] })),
      },
    };
    expect(2000 * 256).toBeGreaterThan(LEFT_BEHIND_ESTIMATE_LIMIT);
    expect(ask(cfg)).toBe(LEFT_BEHIND_UNKNOWN);
  });
});
