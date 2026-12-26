import { describe, expect, it } from "vitest";
import { overlaps, segmentHitsBox, tightBox } from "../src/core/collide";
import { buildChart } from "../src/core/chart";
import type { LineNode, SceneNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/** A task that starts before the one it depends on ends had the arrow drawn back through its bar and its dates. */
const plan = (more: Partial<ChartConfig> = {}): SceneNode[] =>
  buildChart({
    kind: "gantt",
    width: 560,
    height: 260,
    data: {
      categories: ["Design", "Build", "Test", "Prep"],
      series: [
        { name: "Start", values: [10, 39, 49, 29] },
        { name: "End", values: [49, 89, 104, 69] },
        { name: "After", values: [4, 1, 2, 3] },
        { name: "Today", values: [69] },
      ],
    },
    ...more,
  } as ChartConfig).nodes;

describe("the dates in a Gantt chart's bars", () => {
  it.each([{}, { decorations: { criticalPath: true } }, { width: 360, height: 150 }])(
    "are not struck by a dependency arrow or the today line: %j",
    (more) => {
      const nodes = plan(more);
      const dates = nodes.filter((n): n is TextNode => n.kind === "text" && /\d–\d/.test(n.text));
      expect(dates.length).toBeGreaterThan(2);
      const bars = nodes.findIndex((n) => /^bar-/.test(n.name ?? ""));
      const over = nodes.filter((n, i): n is LineNode => n.kind === "line" && i > bars);
      for (const d of dates) {
        const ink = tightBox(d);
        expect(over.filter((l) => segmentHitsBox(l.x1, l.y1, l.x2, l.y2, ink)).map((l) => l.name)).toEqual([]);
      }
      expect(nodes.filter((n) => /^dep-head-/.test(n.name ?? ""))).toHaveLength(4);
      expect(nodes.findIndex((n) => n.name === "today-line")).toBeLessThan(bars);
    },
  );

  it("an arrow back ends at the edge of its bar, over it or under it by where the other task is", () => {
    const nodes = plan();
    const at = (name: string) => nodes.find((n) => n.name === name) as { x: number; y: number; w: number; h: number };
    const head = (c: number) =>
      nodes.find((n) => n.name === `dep-head-${c}`) as { x: number; y: number; angle: number };
    expect(head(1).angle).toBe(90);
    expect(Math.abs(head(1).y - at("bar-1").y)).toBeLessThan(1.5);
    expect(head(0).angle).toBe(-90);
    expect(Math.abs(head(0).y - (at("bar-0").y + at("bar-0").h))).toBeLessThan(1.5);
    expect(overlaps({ x: head(1).x, y: at("bar-1").y, w: 1, h: 1 }, at("bar-1"))).toBe(true);
  });
});
