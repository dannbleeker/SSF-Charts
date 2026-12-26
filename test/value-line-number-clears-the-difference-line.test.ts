import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { tightBox } from "../src/core/collide";
import type { LineNode, TextNode } from "../src/core/scene";

it("a value line's number is not struck by the level line of a difference arrow", () => {
  const nodes = buildChart({
    kind: "stacked",
    width: 640,
    height: 360,
    title: "Revenue",
    style: { fontSize: 12 },
    data: {
      categories: ["Q1 24", "Q2 24", "Q3 24", "Q4 24", "Q1 25", "Q2 25", "Q3 25", "Q4 25"],
      series: [
        { name: "Product", values: [310, 330, 360, 420, 400, 450, 480, 540] },
        { name: "Services", values: [120, 130, 150, 170, 180, 200, 230, 260] },
      ],
    },
    decorations: {
      totals: true,
      segmentLabels: true,
      difference: { from: 0, to: 7 },
      valueLines: [
        { mode: "value", value: 400 },
        { mode: "value", value: 600 },
      ],
    },
  }).nodes;
  const levels = nodes.filter((n): n is LineNode => n.kind === "line" && /^diff-/.test(n.name ?? "") && n.y1 === n.y2);
  const labels = nodes.filter((n): n is TextNode => n.kind === "text" && /^value-line/.test(n.name ?? ""));
  expect(levels.length).toBeGreaterThan(0);
  expect(labels.map((t) => t.text).sort()).toEqual(["400", "600"]);
  const struck = labels.filter((t) => {
    const b = tightBox(t);
    return levels.some(
      (l) =>
        l.y1 > b.y + b.h * 0.2 &&
        l.y1 < b.y + b.h * 0.8 &&
        Math.min(l.x1, l.x2) < b.x + b.w &&
        Math.max(l.x1, l.x2) > b.x,
    );
  });
  expect(struck.map((t) => t.text)).toEqual([]);
});
