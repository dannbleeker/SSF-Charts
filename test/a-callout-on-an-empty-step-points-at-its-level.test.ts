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
});
