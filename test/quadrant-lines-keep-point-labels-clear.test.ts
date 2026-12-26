import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { overlaps, tightBox } from "../src/core/collide";
import type { LineNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/** A point's label read across a dashed quadrant line when its first place crossed it, though another place was clear. */
for (const kind of ["bubble", "scatter"] as const)
  it(`${kind}: no point label is written across a quadrant line, and none is lost`, () => {
    const names = ["Fleet Telematics", "Wearable Health Band", "Smart Meter", "Drone Survey"];
    const at = [
      [44, 70, 30],
      [45, 20, 40],
      [20, 55, 20],
      [75, 30, 50],
    ];
    for (const width of [480, 640, 960]) {
      const cfg = {
        kind,
        width,
        height: (width * 5) / 8,
        data: {
          categories: names,
          series: ["X", "Y", "Size"]
            .slice(0, kind === "bubble" ? 3 : 2)
            .map((name, k) => ({ name, values: at.map((p) => p[k]) })),
        },
        decorations: { quadrants: { x: 50, y: 45, labels: ["A", "B", "C", "D"] } },
      } as ChartConfig;
      const nodes = buildChart(cfg).nodes;
      const labels = nodes.filter((n): n is TextNode => n.kind === "text" && /^label-\d+$/.test(n.name ?? ""));
      const lines = nodes.filter((n): n is LineNode => n.kind === "line" && /^quadrant-[xy]$/.test(n.name ?? ""));
      expect(lines).toHaveLength(2);
      expect(labels, `${kind} ${width}`).toHaveLength(names.length);
      for (const l of labels)
        for (const q of lines)
          expect(
            overlaps(tightBox(l), {
              x: Math.min(q.x1, q.x2),
              y: Math.min(q.y1, q.y2),
              w: Math.abs(q.x2 - q.x1) + 1,
              h: Math.abs(q.y2 - q.y1) + 1,
            }),
            `${kind} ${width} ${l.text} across ${q.name}`,
          ).toBe(false);
    }
  });
