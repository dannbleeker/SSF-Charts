import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { tightBox } from "../src/core/collide";
import type { LineNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/** Whether a line runs through the digits of the number `name`. */
const struckBy = (cfg: object, name: string, lines: RegExp) => {
  const nodes = buildChart(cfg as ChartConfig).nodes;
  const box = tightBox(nodes.find((n) => n.name === name) as TextNode);
  const top = box.y + box.h * 0.2;
  const bottom = box.y + box.h * 0.8;
  return nodes.some((n): n is LineNode => {
    if (n.kind !== "line" || !lines.test(n.name ?? "")) return false;
    const from = Math.max(Math.min(n.x1, n.x2), box.x);
    const to = Math.min(Math.max(n.x1, n.x2), box.x + box.w);
    const at = (x: number) => n.y1 + ((n.y2 - n.y1) * (x - n.x1)) / (n.x2 - n.x1);
    return from < to && Math.min(at(from), at(to)) < bottom && Math.max(at(from), at(to)) > top;
  });
};

it("goes along its bar off a value line where there is no room over or under it", () => {
  const cfg = {
    kind: "combo",
    width: 640,
    height: 360,
    combo: { columns: "waterfall" },
    decorations: {
      valueLines: [{ mode: "mean" }, { mode: "value", value: 60 }],
    },
    data: {
      categories: ["East", "South", "Benelux", "North", "West"],
      series: [
        { name: "Benelux", values: [86, 43, 32, 73, 44] },
        { name: "East", values: [38, 66, 41, 65, 58] },
        { name: "Margin %", values: [17, 23, 9, 18, 12], type: "line" },
      ],
    },
  };
  expect(struckBy(cfg, "label-0-s0", /^value-line-\d+$/)).toBe(false);
});

it("goes up or down and along at once off a combo line that slants under it", () => {
  const cfg = {
    kind: "combo",
    width: 480,
    height: 200,
    combo: { columns: "waterfall" },
    style: { fontSize: 12 },
    decorations: { segmentLabels: true, valueLines: [{ mode: "value", value: 18 }] },
    data: {
      categories: ["c0", "c1", "c2", "c3"],
      series: [
        { name: "s0", values: [18, -19, -6, 53] },
        { name: "s1", values: [41, 89, 71, -5] },
        { name: "s2", values: [30, -16, 59, 53] },
        { name: "l", type: "line", values: [59, 126, 96, 18] },
      ],
    },
  };
  expect(struckBy(cfg, "label-1-s1", /^combo-line-/)).toBe(false);
});
