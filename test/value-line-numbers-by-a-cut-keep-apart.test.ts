import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { overlaps, tightBox, type Box } from "../src/core/collide";
import type { SceneNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

const cut = (kind: string, values: number[], lines: number[], more: object = {}): ChartConfig =>
  ({
    kind,
    width: 480,
    height: 300,
    axisBreak: { from: 150, to: 2000 },
    data: { categories: ["A", "B", "C", "D", "E"], series: [{ name: "S", values }] },
    decorations: { valueAxis: true, totals: true, valueLines: lines.map((value) => ({ mode: "value", value })) },
    ...more,
  }) as unknown as ChartConfig;
const texts = (nodes: SceneNode[], name: RegExp) =>
  nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text && name.test(n.name ?? ""));
const ink = (t: TextNode): Box => {
  const b = tightBox(t);
  return { ...b, y: b.y + b.h * 0.18, h: b.h * 0.68 };
};
const pairs = (all: TextNode[]) =>
  all.flatMap((a, i) =>
    all
      .slice(i + 1)
      .filter((b) => overlaps(ink(a), ink(b)))
      .map((b) => `${a.text} on ${b.text}`),
  );

describe("the numbers of value lines by a cut", () => {
  it.each(["clustered", "stacked", "waterfall"])("two of them never share a place: %s", (kind) => {
    const bad: string[] = [];
    for (let first = 10; first <= 140; first += 10)
      for (const apart of [0.5, 2, 6, 12, 20, 30, 74]) {
        const { nodes } = buildChart(cut(kind, [20, 40, 60, 2500, 30], [first, first + apart]));
        for (const p of pairs(texts(nodes, /^value-line-label-/))) bad.push(`${first}+${apart}: ${p}`);
      }
    expect(bad).toEqual([]);
  });
  it("three lines hide no number and strike no total", () => {
    const { nodes } = buildChart(cut("clustered", [100, 60, 80, 3000, 90], [508, 2056, 2239]));
    expect(pairs(texts(nodes, /^(?:value-line-label|total)-/))).toEqual([]);
    const lines = nodes.flatMap((n) => (n.kind === "line" && /^value-line-\d+$/.test(n.name ?? "") ? [n.y1] : []));
    const struck = texts(nodes, /^total-/).filter((t) => lines.some((y) => y > ink(t).y && y < ink(t).y + ink(t).h));
    expect(struck.map((t) => t.text)).toEqual([]);
  });
});
