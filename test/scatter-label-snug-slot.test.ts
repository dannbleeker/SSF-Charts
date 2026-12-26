import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { placeLabels } from "../src/core/labels";
import type { ChartConfig } from "../src/core/types";
import type { TextNode } from "../src/core/scene";
import { inkOf } from "./helpers/label-ink";

/**
 * A point label in a crowded bubble chart was printed on a quadrant's name though there was room for it: the eight slots
 * round a bubble leave a gap of 2pt, and the slot under "Lakeside Utilities" met the next bubble's box by 0.4pt, which is
 * the blank of the label's line box, not its ink. The same four slots closer in take it.
 */
describe("point labels of a bubble chart with quadrants", () => {
  const bubbles = (): ChartConfig =>
    ({
      kind: "bubble",
      width: 480,
      height: 300,
      title: "Margin vs growth by region",
      valueAxisTitle: "EBIT margin (%)",
      style: { fontSize: 12 },
      data: {
        categories: [
          "Acme Industrial Holdings",
          "Brightwater Consolidated",
          "Cresta Logistics Group",
          "Dunmore Packaging",
          "Eastgate Retail Partners",
          "Fairhaven Foods International",
          "Granite Peak Mining",
          "Harbor Light Shipping",
          "Ironbridge Capital",
          "Juniper Health Systems",
          "Kestrel Aerospace",
          "Lakeside Utilities",
        ],
        series: [
          { name: "X", values: [3.1, 5, 8.4, 7.7, 9.4, 12.6, 13.7, 15.6, 16.4, 16.1, 18.4, 20.2] },
          { name: "Y", values: [19.4, 17.3, 15.1, 23.3, 21.1, 13.9, 29.2, 17.7, 16.7, 30.8, 26, 30.7] },
          { name: "Size", values: [302, 945, 179, 198, 86, 514, 300, 342, 709, 511, 232, 538] },
          { name: "Group", values: [1, 2, 3, 1, 2, 3, 1, 2, 3, 1, 2, 3] },
        ],
      },
      decorations: {
        seriesLabels: true,
        segmentLabels: true,
        quadrants: { x: 9, y: 20, labels: ["Stars", "Question marks", "Cash cows", "Dogs"] },
      },
    }) as ChartConfig;

  it("keep Lakeside's name off the quadrant's, and leave no name out", () => {
    const scene = buildChart(bubbles());
    const labels = scene.nodes.filter((n): n is TextNode => n.kind === "text" && /^label-/.test(n.name ?? ""));
    const lakeside = labels.find((l) => l.text === "Lakeside Utilities");
    expect(lakeside).toBeDefined();
    const a = inkOf(lakeside!);
    for (const q of scene.nodes.filter(
      (n): n is TextNode => n.kind === "text" && /^quadrant-label-/.test(n.name ?? ""),
    )) {
      const b = inkOf(q);
      expect(a.x0 < b.x1 && b.x0 < a.x1 && a.y0 < b.y1 && b.y0 < a.y1, `Lakeside Utilities on ${q.text}`).toBe(false);
    }
    // The label that took Lakeside's place on the bubble above is now drawn instead of dropped.
    expect(labels.map((l) => l.text)).toContain("Juniper Health Systems");
  });

  it("takes a closer slot only where the eight round the mark are all taken", () => {
    const req = { cx: 100, cy: 100, r: 10, w: 40, h: 16 };
    const bounds = { x: 0, y: 0, w: 300, h: 200 };
    // Room all round: the first slot, east of the mark.
    expect(placeLabels([req], bounds).map((p) => p.slot)).toEqual([0]);
    // E, W, N, NE and NW are shut by a block above, SE and SW by one each side, and S by a strip a third of a point
    // into its box: only the same slot 0.5pt closer to the mark is clear.
    const shut = [
      { x: 40, y: 70, w: 120, h: 38 },
      { x: 125, y: 109, w: 35, h: 17 },
      { x: 40, y: 109, w: 30, h: 17 },
      { x: 75, y: 127.6, w: 50, h: 12 },
    ];
    expect(placeLabels([req], bounds, shut, 2, true).map((p) => p.slot)).toEqual([11]);
    // The last-resort pass does not: there a closer slot only covers another axis number.
    expect(placeLabels([req], bounds, shut)).toEqual([]);
  });
});
