import { describe, expect, it } from "vitest";
import { decorationNodes } from "../src/core/decor";
import { resolveStyle } from "../src/core/style";
import type { LineNode, TextNode } from "../src/core/scene";
import type { ChartConfig, LayoutAnchors } from "../src/core/types";

/**
 * Where the right of the arrow has no room, the caption flips to its left. The test for room measured the bold caption
 * by its estimate alone, so a caption whose estimate fitted and whose ink (up to a fifth wider, a short "+100%" most of
 * all) did not stood past the chart's edge. Called as the layout does, before the settling pass that mends most of it
 * (a chart too big to tidy never gets that pass).
 */
const anchors: LayoutAnchors = {
  categoryX: [50, 150],
  categoryWidth: [40, 40],
  columnTop: [200, 100],
  columnValue: [50, 100],
  baselineY: 300,
  plot: { x: 0, y: 0, w: 300, h: 300 },
  valueToY: (v: number) => 300 - v * 2,
};
const off = {
  segmentLabels: false,
  seriesLabels: false,
  totals: false,
  categoryAxis: false,
  valueAxis: false,
  legend: false,
  gridlines: false,
};
const caption = (width: number, fontSize: number) => {
  const cfg: ChartConfig = {
    kind: "clustered",
    width,
    height: 300,
    data: { categories: ["A", "B"], series: [{ name: "S", values: [50, 100] }] },
  };
  const style = resolveStyle({ fontSize });
  const nodes = decorationNodes(cfg, style, { ...off, difference: { from: 0, to: 1 } }, anchors, []);
  return {
    cap: nodes.find((n): n is TextNode => n.name === "diff-label")!,
    arrow: nodes.find((n): n is LineNode => n.name === "diff-line")!,
  };
};

describe("the difference caption's flip allows for its bold ink", () => {
  it("flips to the arrow's left when its ink, not just its estimate, would pass the edge", () => {
    // The arrow stands at 180; "+100%" at 14 estimates 40.6 wide: 180 + 3 + 40.6 + 2 fits 229, its ink (x1.2) does not.
    const { cap, arrow } = caption(229, 14);
    expect(arrow.x1).toBeCloseTo(180, 5);
    expect(cap.x + cap.w).toBeLessThanOrEqual(arrow.x1);
  });
  it("stays on the right where the ink has the room too", () => {
    const { cap, arrow } = caption(260, 14);
    expect(cap.x).toBeCloseTo(arrow.x1 + 3, 5);
  });
});
