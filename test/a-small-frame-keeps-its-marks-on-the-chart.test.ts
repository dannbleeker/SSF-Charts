import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

type Shape = Omit<ChartConfig, "width" | "height" | "style" | "title">;
const s = (name: string, values: (number | null)[]) => ({ name, values });
const cats = ["North", "South", "East", "West", "Centre", "Other place"];
const two = [s("a", [5, 3, 2, 6, 1, 4]), s("b", [3, 2, 4, 1, 2, 5])];

/** Shapes a small frame drew partly off itself, which the frame gate's samples do not reach. */
const SHAPES: Record<string, Shape> = {
  "waffle chips": { kind: "waffle", data: { categories: cats, series: [two[0]] } },
  "grouped boxplot legend": {
    kind: "boxplot",
    data: { categories: ["a", "b"], series: [s("G1|x", [1, 2]), s("G1|y", [4, 5]), s("G2|x", [8, 9])] },
  },
  "heatmap totals and key": { kind: "heatmap", data: { categories: cats, series: two }, heatmap: { totals: "both" } },
  "gantt brackets and milestone": {
    kind: "gantt",
    data: {
      categories: ["a | o | r", "b", "c"],
      series: [
        s("Start", [1, 3, null]),
        s("End", [4, 8, null]),
        s("Bracket long name", [1, 8, null]),
        s("Milestone", [null, 8, null]),
      ],
    },
  },
};

describe.each(Object.entries(SHAPES))("%s", (_, shape) => {
  it("draws no rect, line or ellipse outside the chart", () => {
    const out: string[] = [];
    for (const [width, height] of [
      [60, 300],
      [80, 60],
      [120, 90],
      [200, 150],
      [300, 60],
      [480, 300],
    ])
      for (const fontSize of [6, 10, 14, 18, 24, 32])
        for (const title of [undefined, "Title"])
          for (const n of buildChart({ ...shape, title, width, height, style: { fontSize } }).nodes) {
            const box =
              n.kind === "rect"
                ? [n.x, n.y, n.x + n.w, n.y + n.h]
                : n.kind === "line"
                  ? [Math.min(n.x1, n.x2), Math.min(n.y1, n.y2), Math.max(n.x1, n.x2), Math.max(n.y1, n.y2)]
                  : n.kind === "ellipse"
                    ? [n.cx - n.rx, n.cy - n.ry, n.cx + n.rx, n.cy + n.ry]
                    : null;
            if (box && Math.max(-box[0], -box[1], box[2] - width, box[3] - height) > 1)
              out.push(`${width}x${height} ${fontSize}pt ${title ?? ""} ${n.name}`);
          }
    expect(out).toEqual([]);
  });
});
