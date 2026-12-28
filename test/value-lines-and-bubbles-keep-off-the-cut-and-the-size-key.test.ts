import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { tightBox } from "../src/core/collide";
import type { SceneNode, TextNode } from "../src/core/scene";
import type { ChartConfig, Decorations } from "../src/core/types";

const texts = (nodes: SceneNode[], re: RegExp) =>
  nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text && re.test(n.name ?? ""));
/** The digits of a text, top to bottom. */
const ink = (t: TextNode) => {
  const b = tightBox(t);
  return { ...b, y: b.y + b.h * 0.2, h: b.h * 0.6 };
};
const through = (t: TextNode, y: number) => ink(t).y < y && ink(t).y + ink(t).h > y;

const cut = (kind: string, width: number, height: number, decorations: Partial<Decorations>, values?: number[]) =>
  buildChart({
    kind,
    width,
    height,
    axisBreak: { from: 150, to: 2000 },
    data: { categories: ["A", "B", "C", "D", "E"], series: [{ name: "S", values: values ?? [100, 60, 80, 3000, 90] }] },
    decorations: { valueAxis: true, totals: true, ...decorations },
  } as ChartConfig).nodes;
const cutLines = (nodes: SceneNode[]) => {
  const band = nodes.find((n) => n.name === "axis-break");
  if (band?.kind !== "rect") throw new Error("no break");
  return [band.y, band.y + band.h];
};
const sizes = [
  [480, 300],
  [640, 400],
  [800, 500],
] as const;

describe("a value line on a broken axis", () => {
  it.each(["clustered", "stacked", "waterfall"])("%s: its number stands off the cut and off its own line", (kind) => {
    let seen = 0;
    for (const [w, h] of sizes)
      for (const value of [20, 70, 95, 110, 148, 160, 300, 1000, 1900, 2050, 2600]) {
        const nodes = cut(kind, w, h, { valueLines: [{ mode: "value", value }] });
        const line = nodes.find((n) => n.name === "value-line-0");
        for (const t of texts(nodes, /^value-line-label-/)) {
          seen++;
          for (const y of cutLines(nodes)) expect(through(t, y), `${w} ${value}`).toBe(false);
          if (line?.kind === "line") expect(through(t, line.y1), `own line, ${w} ${value}`).toBe(false);
        }
      }
    expect(seen).toBeGreaterThan(20);
  });

  it.each(["clustered", "stacked"])("%s: strikes no column's total, the mean in the cut included", (kind) => {
    for (const [w, h] of sizes)
      for (const line of [
        { mode: "mean" } as const,
        ...[80, 95, 100, 110, 120, 140, 500, 1500].map((value) => ({ mode: "value", value }) as const),
      ]) {
        const nodes = cut(kind, w, h, { valueLines: [line] });
        const at = nodes.find((n) => n.name === "value-line-0");
        if (at?.kind !== "line") throw new Error("no line");
        for (const t of texts(nodes, /^total-/))
          expect(through(t, at.y1), `${w} ${JSON.stringify(line)} ${t.text}`).toBe(false);
      }
  });
});

it("a callout's bubble stands off the lines of the cut", () => {
  for (const [w, h] of sizes)
    for (const category of [0, 1, 2, 4]) {
      const nodes = cut("clustered", w, h, { callouts: [{ category, text: "Low" }] }, [20, 40, 60, 2500, 30]);
      const [text] = texts(nodes, /^callout-text-/);
      expect(text).toBeDefined();
      for (const y of cutLines(nodes)) expect(through(text, y), `${w} ${category}`).toBe(false);
    }
});

it("a trend's statistics stand off the circles of the size key", () => {
  const row = (name: string, values: number[]) => ({ name, values });
  const X = [50, 32, 60, 42, 29, 34, 23, 79, 76, 58];
  const { nodes } = buildChart({
    kind: "bubble",
    width: 480,
    height: 300,
    title: "Bubble",
    data: {
      categories: X.map((_, i) => `P${i}`),
      series: [
        row("X", X),
        row("Y", [44, 26, 52, 34, 38, 39, 30, 75, 63, 62]),
        row("Size", [63, 60, 70, 80, 95, 46, 51, 44, 74, 61]),
        row(
          "Trend",
          X.map(() => 1),
        ),
        row("Group", [2, 1, 2, 2, 1, 2, 1, 3, 3, 2]),
      ],
    },
  } as ChartConfig);
  const [stats] = texts(nodes, /^trend-stats$/);
  const b = tightBox(stats);
  const rings = nodes.flatMap((n) => (n.kind === "ellipse" && /^size-legend-\d/.test(n.name ?? "") ? [n] : []));
  expect(rings.length).toBeGreaterThan(0);
  for (const r of rings) {
    const dx = r.cx - Math.min(Math.max(r.cx, b.x), b.x + b.w);
    const dy = r.cy - Math.min(Math.max(r.cy, b.y), b.y + b.h);
    expect(Math.hypot(dx, dy)).toBeGreaterThanOrEqual(r.rx);
  }
});
