import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { tightBox } from "../src/core/collide";
import type { TextNode } from "../src/core/scene";

const X = [10, 12, 15, 18, 20, 22, 25, 27, 30, 33, 35, 38, 40, 42, 45, 48];
const Y = [110, 118, 131, 150, 152, 171, 170, 198, 204, 213, 236, 229, 262, 251, 280, 288];

/** The note stands at the end of the fit, where a rising fit has its last points: a dot covered "0.001". */
for (const [width, height] of [
  [480, 300],
  [640, 360],
  [360, 240],
])
  it(`R² and p keep off the points at ${width} x ${height}`, () => {
    const { nodes } = buildChart({
      kind: "scatter",
      width,
      height,
      data: {
        categories: X.map((_, i) => `M${i + 1}`),
        series: [
          { name: "X", values: X },
          { name: "Y", values: Y },
          { name: "Trend", values: X.map(() => 1) },
        ],
      },
      decorations: { valueAxis: true, categoryAxis: true, segmentLabels: false },
    });
    const b = tightBox(nodes.find((n): n is TextNode => n.kind === "text" && n.name === "trend-stats")!);
    const points = nodes.filter((n) => n.kind === "ellipse" && /^point-/.test(n.name ?? ""));
    expect(points).toHaveLength(X.length);
    const under = points.filter(
      (p) =>
        p.kind === "ellipse" &&
        p.cx + p.rx > b.x &&
        p.cx - p.rx < b.x + b.w &&
        p.cy + p.ry > b.y &&
        p.cy - p.ry < b.y + b.h,
    );
    expect(under.map((p) => p.name)).toEqual([]);
  });
