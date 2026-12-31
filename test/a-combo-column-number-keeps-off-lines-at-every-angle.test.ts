import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { tightBox } from "../src/core/collide";
import type { ChartConfig } from "../src/core/types";
import type { LineNode, RectNode, SceneNode, TextNode } from "../src/core/scene";

// A combo's column number is moved off the line and its marks upright and sideways, takes the place in its bar with the
// fewest strokes on it, and leaves a line's own number the room it needs to be said.

const build = (cfg: unknown) => buildChart(cfg as ChartConfig).nodes;
const text = (nodes: SceneNode[], name: string) => nodes.find((n): n is TextNode => n.name === name);

/** Whether a slanted or upright line of one of these names runs through the digits of `t`. */
const struck = (nodes: SceneNode[], t: TextNode, names: RegExp) => {
  const box = tightBox(t);
  const [x, y, h] = [box.x, box.y + box.h * 0.28, box.h * 0.44];
  return nodes
    .filter((n): n is LineNode => n.kind === "line" && names.test(n.name ?? "") && n.x1 !== n.x2)
    .some((l) => {
      const from = Math.max(Math.min(l.x1, l.x2), x);
      const to = Math.min(Math.max(l.x1, l.x2), x + box.w);
      if (from >= to) return false;
      const at = (q: number) => l.y1 + ((l.y2 - l.y1) * (q - l.x1)) / (l.x2 - l.x1);
      return Math.min(at(from), at(to)) < y + h && Math.max(at(from), at(to)) > y;
    });
};

const onMarker = (nodes: SceneNode[], t: TextNode) => {
  const b = tightBox(t);
  return nodes
    .filter((n): n is RectNode => n.kind === "rect" && /^combo-marker-/.test(n.name ?? ""))
    .some((m) => m.x < b.x + b.w && b.x < m.x + m.w && m.y < b.y + b.h * 0.8 && b.y + b.h * 0.2 < m.y + m.h);
};

describe("a combo column number and the lines", () => {
  it("is moved off the line and its mark when the chart is sideways", () => {
    const nodes = build({
      kind: "combo",
      horizontal: true,
      width: 320,
      height: 360,
      data: {
        categories: ["C0", "C1", "C2", "C3", "C4", "C5"],
        series: [
          { name: "Sales", values: [11, 19, 25, 30, 77, 18] },
          { name: "Target", type: "line", values: [64, 23, 55, 86, 103, 8] },
        ],
      },
    });
    const covered = nodes.filter(
      (n): n is TextNode =>
        n.kind === "text" && /^label-/.test(n.name ?? "") && (onMarker(nodes, n) || struck(nodes, n, /^combo-line-/)),
    );
    expect(covered.map((t) => t.text)).toEqual([]);
  });

  it("goes on to a clear place rather than one with fewer strokes left on it", () => {
    const nodes = build({
      kind: "combo",
      width: 480,
      height: 240,
      data: {
        categories: ["c0", "c1"],
        series: [
          { name: "a", values: [364, 784] },
          { name: "l", type: "line", values: [467, 872] },
        ],
      },
      decorations: {
        segmentLabels: true,
        valueLines: [{ mode: "value", value: 400 }],
        difference: { from: 0, to: 1 },
      },
    });
    const columns = nodes.filter((n): n is TextNode => n.kind === "text" && /^label-\d/.test(n.name ?? ""));
    expect(
      columns.filter((t) => struck(nodes, t, /^(value-line-\d|combo-line|difference)/)).map((t) => t.text),
    ).toEqual([]);
  });

  it("leaves the line's number its place, where the column's would stand on it", () => {
    const nodes = build({
      kind: "combo",
      width: 640,
      height: 360,
      data: {
        categories: ["A", "B", "C", "D", "E", "F", "G"].map((c) => "Item " + c),
        series: [
          { name: "North", values: [87, -38, -51, -32, 36, 19, -37] },
          { name: "South", values: [90, -42, -55, 38, -27, 10, 66] },
          { name: "Margin %", type: "line", values: [36, 17, 28, 21, 10, 13, 65] },
        ],
      },
      decorations: { segmentLabels: true, totals: true },
    });
    expect(text(nodes, "combo-label-0-4")?.text).toBe("10");
  });

  it("is not held on a mark by the zero line it would stand beside, sideways", () => {
    const nodes = build({
      kind: "combo",
      width: 480,
      height: 300,
      data: {
        categories: ["Item A", "Item B", "Item C", "Item D"],
        series: [
          { name: "North", values: [-28, 4, -44, -4] },
          { name: "South", values: [32, 23, -60, 43] },
          { name: "East", values: [-6, 5, 55, -12] },
          { name: "Margin %", type: "marker", values: [28, 61, 38, 25] },
          { name: "Target", type: "line", values: [6, 21, 11, 32] },
          { name: "Plan", type: "line", values: [11, 11, 32, 36] },
        ],
      },
      style: { fontSize: 8 },
      decorations: { segmentLabels: true, totals: true, difference: { from: 0, to: 3, percent: false } },
      combo: { columns: "clustered" },
      horizontal: true,
      axisBreak: { from: 20, to: 40 },
    });
    const south = nodes.find((n): n is TextNode => n.kind === "text" && n.text === "23")!;
    expect(onMarker(nodes, south)).toBe(false);
  });
});

describe("a column number's corner and the lines' numbers", () => {
  const said = (nodes: SceneNode[]) =>
    nodes.filter((n): n is TextNode => n.kind === "text" && /^combo-label-/.test(n.name ?? "")).map((n) => n.text);

  it("is not taken where a line's number then has no room, over the point", () => {
    const series = (name: string, values: number[], type?: string) => ({ name, values, type });
    const nodes = build({
      kind: "combo",
      width: 480,
      height: 300,
      data: {
        categories: ["2021", "2022", "2023", "2024", "2025", "2026", "2027", "2028"],
        series: [
          series("S0", [79, 68, 19, 21, 63, 45, 88, 31]),
          series("S1", [24, 55, 54, 48, 71, 72, 51, 95]),
          series("Margin", [32, 41, 94, 3, 38, 87, 81, 82], "line"),
          series("Plan", [52, 21, 15, 4, 6, 68, 63, 34], "line"),
        ],
      },
    });
    expect(text(nodes, "combo-label-1-3")?.text).toBe("4");
  });

  it("nor under it, where a second line's number goes", () => {
    const nodes = build({
      kind: "combo",
      width: 480,
      height: 180,
      data: {
        categories: ["C1", "C3", "C4"],
        series: [
          { name: "S0", values: [78, 45, 8] },
          { name: "S1", values: [84, 19, -17] },
          { name: "Line 0", type: "marker", values: [6, 28, -52] },
          { name: "Line 1", type: "line", values: [19, 38, 50] },
        ],
      },
      style: { fontSize: 12 },
      decorations: { segmentLabels: true, totals: true },
    });
    expect(said(nodes)).toContain("38");
  });
});
