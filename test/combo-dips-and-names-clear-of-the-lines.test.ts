import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { tightBox } from "../src/core/collide";
import { lineMeetsBox } from "../src/core/layout/line-labels";
import { contrastRatio } from "../src/core/color";
import type { LineNode, RectNode, SceneNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

const nodesOf = (cfg: unknown) => buildChart(cfg as ChartConfig).nodes;
const text = (nodes: SceneNode[], words: string) =>
  nodes.find((n): n is TextNode => n.kind === "text" && n.text === words)!;
const lines = (nodes: SceneNode[]) =>
  nodes.filter((n): n is LineNode => n.kind === "line" && /^combo-line-/.test(n.name ?? ""));
const struck = (nodes: SceneNode[], words: string) => {
  const b = tightBox(text(nodes, words));
  return lines(nodes).some((l) => lineMeetsBox(l, { x: b.x + 1, y: b.y, w: b.w - 2, h: b.h * 0.8 }));
};

describe("the number at a line's low point in an upright combo", () => {
  const combo = (lineAxes: string | undefined, orders: number[]) => ({
    kind: "combo",
    width: 640,
    height: 400,
    combo: { lineAxes },
    data: {
      categories: ["Jan", "Feb", "Mar", "Apr"],
      series: [
        { name: "Revenue", values: [40, 48, 45, 60] },
        { name: "NPS", type: "line", values: [30, 45, 42, 55] },
        { name: "Orders k", type: "line", values: orders },
      ],
    },
    decorations: { seriesLabels: true, segmentLabels: true },
  });

  it("stands under its point, inside the column, in an ink that is read there", () => {
    const nodes = nodesOf(combo("independent", [1200, 1500, 1400, 1900]));
    expect(struck(nodes, "1,400")).toBe(false);
    const label = text(nodes, "1,400");
    const box = tightBox(label);
    const mark = nodes.find((n): n is RectNode => n.name === "combo-marker-1-2")!;
    expect(box.y).toBeGreaterThan(mark.y + mark.h / 2);
    const column = nodes.find((n): n is RectNode => n.kind === "rect" && n.name === "seg-0-2")!;
    expect(box.y + box.h).toBeLessThanOrEqual(column.y + column.h);
    expect(contrastRatio(label.color, column.fill as string)).toBeGreaterThanOrEqual(3);
  });

  it("stands under it in the air over the columns too, and stays over a high point", () => {
    const nodes = nodesOf(combo(undefined, [1200, 1500, 1400, 1900]));
    expect(struck(nodes, "1,400")).toBe(false);
    const yOf = (words: string) => tightBox(text(nodes, words)).y;
    const markY = (c: number) => nodes.find((n): n is RectNode => n.name === `combo-marker-1-${c}`)!.y;
    expect(yOf("1,400")).toBeGreaterThan(markY(2));
    expect(yOf("1,500")).toBeLessThan(markY(1));
  });
});

describe("the names of a sideways waterfall's lines", () => {
  it("go further along their row rather than across a line", () => {
    const nodes = nodesOf({
      kind: "combo",
      horizontal: true,
      width: 640,
      height: 380,
      combo: { columns: "waterfall" },
      waterfall: { totalIndices: [3] },
      data: {
        categories: ["Q1", "Q2", "Q3", "Q4"],
        series: [
          { name: "Delta", values: [100, 20, -15, 105] },
          { name: "Operating margin after restructuring %", type: "line", values: [40, 42, 38, 44] },
          { name: "Capital expenditure ratio, trailing", type: "line", values: [20, 25, 22, 30] },
        ],
      },
      decorations: { seriesLabels: true, segmentLabels: true },
    });
    expect(struck(nodes, "Operating margin after restructuring %")).toBe(false);
    expect(struck(nodes, "Capital expenditure ratio, trailing")).toBe(false);
  });
});

describe("a bubble chart's size key among typed quadrant names", () => {
  it("is left out where another corner would take a bubble's name", () => {
    const nodes = nodesOf({
      kind: "bubble",
      width: 400,
      height: 250,
      style: { fontSize: 16 },
      data: {
        categories: ["Alpha", "Bravo Corp", "Core", "Delta Systems", "Echo", "Foxtrot Labs", "Golf", "Hotel Group"],
        series: [
          { name: "X", values: [26, 85, 56, 66, 77, 38, 75, 39] },
          { name: "Y", values: [56, 85, 72, 8, 80, 94, 6, 2] },
          { name: "Size", values: [12, 55, 48, 10, 61, 40, 45, 46] },
        ],
      },
      title: "k8",
      decorations: { quadrants: { x: 50, y: 50, labels: ["Niche players", "Leaders", "Challengers", "Visionaries"] } },
    });
    const labels = nodes.filter((n) => n.kind === "text" && /^label-\d+$/.test(n.name ?? "") && n.text);
    expect(labels).toHaveLength(7);
    expect(nodes.some((n) => /^size-legend/.test(n.name ?? ""))).toBe(false);
  });
});
