/**
 * The square of colour before a clustered column's name is part of the name: it goes where the name goes, nothing is put on it, and it
 * is not left alone when the name is dropped. A combo line's numbers keep off the lines of a broken axis, as the columns' do.
 */
import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { overlaps, tightBox } from "../src/core/collide";
import type { RectNode, SceneNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

const six = ["C0", "C1", "C2", "C3", "C4", "C5"];
const series = (rows: Record<string, number[]>) => Object.entries(rows).map(([name, values]) => ({ name, values }));

const clustered = (text: string): ChartConfig => ({
  kind: "clustered",
  width: 360,
  height: 200,
  style: { fontSize: 12 },
  data: {
    categories: six,
    series: series({ US0: [34, 11, 9, 27, 36, 54], Store1: [26, 53, 24, 20, 49, 7], B2B2: [15, 5, 23, 45, 31, 11] }),
  },
  decorations: { seriesLabels: true, totals: true, callouts: [{ category: 5, series: 2, text }] },
});

const combo = (fontSize: number): ChartConfig => ({
  kind: "combo",
  combo: { columns: "clustered" },
  secondaryAxis: true,
  width: 360,
  height: 300,
  style: { fontSize },
  data: {
    categories: six,
    series: [
      ...series({
        Retail0: [14, 33, 57, 18, 9, 38],
        Store1: [58, 45, 44, 58, 56, 37],
        Retail2: [56, 63, 48, 47, 22, 64],
        Store3: [33, 44, 49, 64, 5, 28],
      }),
      { name: "GM%", values: [9, 6, 9, 8, 7, 2], type: "line" as const },
    ],
  },
  decorations: {
    seriesLabels: true,
    valueAxis: true,
    difference: { from: 0, to: 5 },
  },
});

const isChip = (n: SceneNode): n is RectNode => n.kind === "rect" && /^legend-chip-/.test(n.name ?? "");
const isName = (n: SceneNode): n is TextNode => n.kind === "text" && /^series-label-/.test(n.name ?? "");

/** Every chip with its name, checked: level with it, right before it, and with no other text, line-end or bubble on it. */
function pairs(cfg: ChartConfig): number {
  const { nodes } = buildChart(cfg);
  const names = nodes.filter(isName);
  const chips = nodes.filter(isChip);
  expect(chips).toHaveLength(names.length);
  names.forEach((name, i) => {
    const chip = chips[i];
    expect(nodes.indexOf(chip)).toBe(nodes.indexOf(name) - 1);
    expect(chip.x + chip.w).toBeLessThanOrEqual(name.x);
    expect(Math.abs(chip.y + chip.h / 2 - (name.y + name.h / 2))).toBeLessThan(0.01);
    expect(name).not.toHaveProperty("swatch");
    for (const n of nodes) {
      if (n.kind === "text" && n.text) expect(overlaps(chip, tightBox(n)), `${n.name} on ${chip.name}`).toBe(false);
      if (n.kind === "rect" && /^callout-box-/.test(n.name ?? ""))
        expect(overlaps(chip, n), String(n.name)).toBe(false);
    }
  });
  return names.length;
}

describe("a clustered column's name and its colour", () => {
  it.each(["Launch week", "Launch"])("stay together beside the callout %s", (text) => {
    expect(pairs(clustered(text))).toBe(3);
  });

  it.each([10, 11, 12])("are not printed over by a combo line's name at %i points", (fontSize) => {
    expect(pairs(combo(fontSize))).toBe(4);
  });

  it("stay together where the name was dragged", () => {
    const cfg = { ...clustered("Launch"), labelOffsets: { "series-label-0": { dx: 5, dy: -30 } } };
    const at = (c: ChartConfig) => buildChart(c).nodes.filter(isChip)[0];
    const [moved, home] = [at(cfg), at(clustered("Launch"))];
    expect(moved.x - home.x).toBeCloseTo(5);
    expect(moved.y - home.y).toBeCloseTo(-30);
  });
});

describe("a combo line's numbers on a broken axis", () => {
  it("stay with their points, on the points' side of the cut", () => {
    for (const other of [[], [44, 120, 97]]) {
      const { nodes } = buildChart({
        kind: "combo",
        width: 480,
        height: 300,
        data: {
          categories: ["Q1", "Q2", "Q3"],
          series: [
            { name: "A", values: [136, 106, 116] },
            { name: "B", values: [187, 81, 215] },
            { name: "L", values: [96, 74, 33], type: "line" },
            ...(other.length ? [{ name: "M", values: other, type: "line" as const }] : []),
          ],
        },
        decorations: { segmentLabels: true },
        axisBreak: { from: 40, to: 80 },
      });
      const middle = (n: SceneNode) => (n as TextNode).y + (n as TextNode).h / 2;
      const marks = nodes.filter((n) => /^combo-marker-/.test(n.name ?? ""));
      for (const t of nodes.filter((n) => /^combo-label-/.test(n.name ?? "")) as TextNode[]) {
        const column = marks.filter((m) => m.name!.split("-")[3] === t.name!.split("-")[3]);
        const own = column.find((m) => m.name === t.name!.replace("label", "marker"))!;
        const { y, h } = tightBox(t);
        const away = (m: SceneNode) => Math.max(y - middle(m), middle(m) - y - h, 0);
        expect(away(own), `${t.text} from its point`).toBeLessThan(t.fontSize * 2);
        for (const m of column) expect(away(m), `${t.text} by ${m.name}`).toBeGreaterThanOrEqual(away(own));
      }
    }
  });

  it("are drawn, across the cut from their point too, where that is the only free place", () => {
    const line = (width: number, A: number[], L: number[], from: number, to: number, totals: boolean) =>
      buildChart({
        kind: "combo",
        width,
        height: 300,
        data: {
          categories: A.map((_, i) => `C${i}`),
          series: [
            { name: "A", values: A },
            { name: "L", type: "line", values: L },
          ],
        },
        decorations: { totals },
        axisBreak: { from, to },
      }).nodes;
    const numbers = (nodes: SceneNode[]) => nodes.filter((n) => /^combo-label-/.test(n.name ?? "")) as TextNode[];
    expect(numbers(line(320, [52, 228], [50, 105], 58, 153, true)).map((n) => n.text)).toEqual(["50", "105"]);
    const nodes = line(480, [110, 63, 209, 38, 65, 194], [177, 163, 166, 241, 33, 249], 39, 111, false);
    const cut = nodes.find((n) => n.name === "axis-break") as RectNode;
    const { y, h } = tightBox(numbers(nodes).find((n) => n.text === "33")!);
    for (const at of [cut.y, cut.y + cut.h]) expect(y + h * 0.25 < at && y + h * 0.75 > at).toBe(false);
  });

  it("stand clear of the lines of the cut", () => {
    const { nodes } = buildChart({
      kind: "combo",
      width: 480,
      height: 300,
      data: {
        categories: ["Q1", "Q2", "Q3"],
        series: [
          { name: "A", values: [114, 116, 130] },
          { name: "B", values: [145, 240, 100] },
          { name: "L", values: [60, 90, 70], type: "line" },
        ],
      },
      decorations: { segmentLabels: true },
      axisBreak: { from: 20, to: 90 },
    });
    const numbers = nodes.filter((n): n is TextNode => n.kind === "text" && /^combo-label-/.test(n.name ?? ""));
    expect(numbers).toHaveLength(3);
    for (const line of nodes)
      if (line.kind === "line" && /^axis-break-/.test(line.name ?? ""))
        for (const t of numbers) {
          const { y, h } = tightBox(t);
          const [top, bottom] = [Math.min(line.y1, line.y2), Math.max(line.y1, line.y2)];
          expect(y + h * 0.8 <= top || y + h * 0.2 >= bottom, `${t.text} on ${line.name}`).toBe(true);
        }
  });
});
