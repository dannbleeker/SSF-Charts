import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { tightBox } from "../src/core/collide";
import type { LineNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

it("does not move a line's number off the axis break onto its own line", () => {
  const nodes = buildChart({
    kind: "combo",
    width: 576,
    height: 360,
    combo: { columns: "waterfall" },
    axisBreak: { from: 9, to: 56 },
    decorations: { segmentLabels: true },
    data: {
      categories: ["c0", "c1", "c2", "c3", "c4"],
      series: [
        { name: "s0", values: [12, 72, 34, 110, 22] },
        { name: "l1", type: "line", values: [23, 9, 30, 44, 134] },
        { name: "l2", type: "line", values: [28, 112, 123, 19, 33] },
      ],
    },
  } as ChartConfig).nodes;
  const box = tightBox(nodes.find((n) => n.name === "combo-label-0-2") as TextNode);
  const digits = { top: box.y + box.h * 0.18, bottom: box.y + box.h * 0.86 };
  const crossing = nodes.filter((n): n is LineNode => {
    if (n.kind !== "line" || !n.name?.startsWith("combo-line-")) return false;
    const from = Math.max(Math.min(n.x1, n.x2), box.x);
    const to = Math.min(Math.max(n.x1, n.x2), box.x + box.w);
    const at = (x: number) => n.y1 + ((n.y2 - n.y1) * (x - n.x1)) / (n.x2 - n.x1);
    return from < to && Math.min(at(from), at(to)) < digits.bottom && Math.max(at(from), at(to)) > digits.top;
  });
  expect(crossing.map((n) => n.name)).toEqual([]);
});

it("does not move a line's number off the axis break onto its own marker", () => {
  for (const height of [440, 470, 500, 510]) {
    const nodes = buildChart({
      kind: "combo",
      width: 620,
      height,
      combo: { columns: "waterfall" },
      axisBreak: { from: 9, to: 56 },
      decorations: { segmentLabels: true },
      data: {
        categories: ["c0", "c1", "c2", "c3", "c4"],
        series: [
          { name: "s0", values: [12, 72, 34, 110, 22] },
          { name: "l1", type: "line", values: [23, 9, 30, 44, 134] },
          { name: "l2", type: "line", values: [28, 112, 123, 19, 33] },
        ],
      },
    } as ChartConfig).nodes;
    const box = tightBox(nodes.find((n) => n.name === "combo-label-1-4") as TextNode);
    const mark = nodes.find((n) => n.name === "combo-marker-1-4");
    if (mark?.kind !== "rect") throw new Error("no marker");
    const digits = box.y + box.h * 0.86 <= mark.y || box.y + box.h * 0.18 >= mark.y + mark.h;
    const beside = box.x + box.w <= mark.x || box.x >= mark.x + mark.w;
    expect(digits || beside, `height ${height}`).toBe(true);
  }
});
