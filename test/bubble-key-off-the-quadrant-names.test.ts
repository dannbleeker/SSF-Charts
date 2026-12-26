import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { overlaps, tightBox } from "../src/core/collide";
import type { EllipseNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/** The bubble size key kept off the bubbles and the trend's text, but was drawn over a quadrant's name in the corner it took. */
it("the bubble size key takes a corner with no quadrant name in it", () => {
  const at: [number, number, number][] = [
    [12, 8, 20],
    [25, 14, 45],
    [33, 30, 30],
    [41, 22, 80],
    [55, 41, 55],
    [62, 38, 25],
    [70, 55, 90],
    [78, 60, 40],
    [85, 49, 60],
    [93, 72, 35],
  ];
  for (const width of [320, 480, 640, 960]) {
    const nodes = buildChart({
      kind: "bubble",
      width,
      height: (width * 5) / 8,
      data: {
        categories: at.map((_, i) => `P${i}`),
        series: ["X", "Y", "Size"].map((name, k) => ({ name, values: at.map((p) => p[k]) })),
      },
      decorations: { quadrants: { x: 50, y: 40, labels: ["Stars", "Leaders", "Laggards", "Cash cows"] } },
    } as ChartConfig).nodes;
    const names = nodes.filter((n): n is TextNode => n.kind === "text" && /^quadrant-label-/.test(n.name ?? ""));
    const rings = nodes.filter((n): n is EllipseNode => n.kind === "ellipse" && /^size-legend-\d/.test(n.name ?? ""));
    expect(names).toHaveLength(4);
    expect(rings).toHaveLength(2);
    for (const r of rings)
      for (const t of names)
        expect(overlaps(tightBox(t), { x: r.cx - r.rx, y: r.cy - r.ry, w: 2 * r.rx, h: 2 * r.ry }), t.text).toBe(false);
  }
});
