/** A callout on a waterfall step with no bar points at the level the chart carries across it, not at zero. */
import { describe, expect, it } from "vitest";
import { layoutWaterfall } from "../src/core/layout/waterfall";
import { DEFAULT_DECOR, DEFAULT_STYLE } from "../src/core/style";
import type { ChartConfig } from "../src/core/types";

const cfg = (horizontal: boolean): ChartConfig => ({
  kind: "waterfall",
  horizontal,
  width: 480,
  height: 300,
  data: { categories: ["Start", "Nothing", "Up"], series: [{ name: "S", values: [100, 0, 20] }] },
});

describe("a waterfall step with no bar", () => {
  it.each([false, true])("is anchored at the carried level (sideways: %s)", (horizontal) => {
    const { columnTop } = layoutWaterfall(cfg(horizontal), DEFAULT_STYLE, DEFAULT_DECOR).anchors;
    expect(columnTop[1]).toBeCloseTo(columnTop[0]);
  });

  it.each([false, true])("is so for an empty detail column too (sideways: %s)", (horizontal) => {
    const c: ChartConfig = {
      ...cfg(horizontal),
      data: { categories: ["Start", "Up", "of which"], series: [{ name: "S", values: [100, 20, null] }] },
      waterfall: { detailGroups: [{ of: 1, indices: [2] }] },
    };
    const { columnTop, columnValue } = layoutWaterfall(c, DEFAULT_STYLE, DEFAULT_DECOR).anchors;
    // Its parts would rise from the parent's base, which is the level the opening bar tops out at.
    expect(columnValue[2]).toBe(100);
    expect(columnTop[2]).toBeCloseTo(columnTop[0]);
  });

  it("counts neither a spacer nor a detail column in the mean", () => {
    const c: ChartConfig = {
      ...cfg(false),
      data: { categories: ["Start", "gap", "Up", "of which"], series: [{ name: "S", values: [100, null, 20, 5] }] },
      waterfall: { spacerIndices: [1], detailGroups: [{ of: 2, indices: [3] }] },
    };
    const { anchors } = layoutWaterfall(c, DEFAULT_STYLE, DEFAULT_DECOR);
    expect(anchors.columnHasData).toEqual([true, false, true, true]);
    expect(anchors.partOfAnother).toEqual([false, false, false, true]);
  });
});
