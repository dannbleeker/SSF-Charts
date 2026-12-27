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
  it("go along their row rather than across a line, but not past another line", () => {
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
    // The only clear place for this one is beside the other line, which it would be taken to name.
    const other = lines(nodes).filter((l) => l.name!.startsWith("combo-line-0-"));
    expect(tightBox(text(nodes, "Capital expenditure ratio, trailing")).x).toBeLessThan(
      Math.min(...other.map((l) => Math.min(l.x1, l.x2))),
    );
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

describe("the ink of a combo line's number", () => {
  const nodes = (columns: string, color: string) =>
    nodesOf({
      kind: "combo",
      width: 480,
      height: 300,
      combo: { lineAxes: "independent", columns },
      data: {
        categories: ["Q1", "Q2", "Q3", "Q4"],
        series: [
          { name: "Base", values: [100, 110, 120, 115] },
          { name: "Marg", type: "line", color, values: [70, 20, 65, 30] },
          { name: "NPS", type: "line", values: [1, 6, 2, 7] },
        ],
      },
    });

  it("is read on the area or the waterfall bar it stands on", () => {
    let seen = 0;
    for (const columns of ["area", "waterfall"]) {
      const all = nodes(columns, "#2a78d6");
      const fills = all.filter((n): n is RectNode => n.kind === "rect" && /^(area|bar)-/.test(n.name ?? ""));
      for (const t of all) {
        if (t.kind !== "text" || !/^combo-label-/.test(t.name ?? "")) continue;
        const b = tightBox(t);
        const [x, y] = [b.x + b.w / 2, b.y + b.h / 2];
        const under = fills.find((f) => x > f.x && x < f.x + f.w && y > f.y && y < f.y + f.h);
        if (!under) continue;
        seen++;
        expect(contrastRatio(t.color as string, under.fill as string), `${t.text} on ${columns}`).toBeGreaterThan(3);
      }
    }
    expect(seen).toBeGreaterThan(2);
  });
});

it("a number half on an area's end and half on the canvas is read on both", () => {
  const all = nodesOf({
    kind: "combo",
    width: 480,
    height: 300,
    combo: { lineAxes: "independent", columns: "area" },
    data: {
      categories: ["Q1", "Q2", "Q3", "Q4"],
      series: [
        { name: "Base", values: [100, 110, 120, 115] },
        { name: "Marg", type: "line", values: [70, 20, 65, 30] },
        { name: "NPS", type: "line", values: [1, 6, 2, 7] },
      ],
    },
  });
  for (const words of ["1.0", "30"]) {
    const ink = text(all, words).color as string;
    expect(contrastRatio(ink, "#ffffff"), words).toBeGreaterThan(3);
    expect(contrastRatio(ink, "#2a78d6"), words).toBeGreaterThan(3);
  }
});
