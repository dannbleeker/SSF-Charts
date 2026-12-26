import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { overlaps, tightBox } from "../src/core/collide";
import { inkBox, paint } from "../src/core/band-labels";
import type { LineNode, RectNode, SceneNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/**
 * A value line's number stands at the left end of its line, and a column there put it half on white and half on grey ("1,500"
 * over a waterfall's first total of 1,840), unreadable on whatever kind. It stays where nothing is under it, else takes the first
 * gap along its line that holds it, else keeps its place with a plate in the chart's background under it.
 */
const line = (value: number) => ({ valueLines: [{ mode: "value", value }] });
const cats = ["FY24", "Volume", "Price", "Mix", "Cost", "FY25"];

const waterfall = (): ChartConfig =>
  ({
    kind: "waterfall",
    width: 640,
    height: 360,
    title: "Bridge",
    data: { categories: cats, series: [{ name: "Change", values: [1840, 240, 130, -30, -170, 0] }] },
    waterfall: { totalIndices: [0, 5] },
    decorations: line(1500),
  }) as ChartConfig;

const columns = (width: number, values: number[], kind: "clustered" | "stacked" = "clustered"): ChartConfig =>
  ({
    kind,
    width,
    height: 300,
    data: {
      categories: values.map((_, i) => `C${i}`),
      series: [
        { name: "2024", values },
        { name: "2025", values: values.map((v) => v * 1.1) },
      ],
    },
    decorations: line(600),
  }) as ChartConfig;

const label = (nodes: SceneNode[]) =>
  nodes.find((n): n is TextNode => n.kind === "text" && n.name === "value-line-label-0")!;
const plate = (nodes: SceneNode[]) =>
  nodes.find((n): n is RectNode => n.kind === "rect" && n.name === "value-line-plate-0");
/** The columns: every filled rectangle that is not a plate or a zone. */
const bars = (nodes: SceneNode[]) =>
  nodes.filter((n): n is RectNode => n.kind === "rect" && /^(bar|seg)-/.test(n.name ?? ""));
const covered = (nodes: SceneNode[]) => {
  const ink = paint(inkBox(label(nodes)));
  return bars(nodes).some((b) => overlaps(ink, b));
};

describe("a value line's number is readable", () => {
  it("a waterfall's number leaves the first total for the first gap", () => {
    const { nodes } = buildChart(waterfall());
    expect(covered(nodes)).toBe(false);
    const first = bars(nodes)[0];
    expect(label(nodes).x).toBeGreaterThan(first.x + first.w);
    expect(plate(nodes)).toBeUndefined();
  });

  it("where it is clear of the columns it stays at the left end of its line", () => {
    const { nodes } = buildChart(columns(640, [120, 90, 110, 70]));
    const ln = nodes.find((n): n is LineNode => n.kind === "line" && n.name === "value-line-0")!;
    expect(label(nodes).x).toBe(ln.x1 + 2);
    expect(plate(nodes)).toBeUndefined();
  });

  it("a stacked chart whose first column is under it moves it into the gap", () => {
    const { nodes } = buildChart(columns(640, [1200, 900, 1100, 700, 1200, 900, 1100, 700], "stacked"));
    expect(covered(nodes)).toBe(false);
    expect(plate(nodes)).toBeUndefined();
  });

  it("with no gap wide enough it keeps its place on a plate in the chart's background", () => {
    const values = Array.from({ length: 12 }, (_, i) => 1200000 + i * 30000);
    for (const [background, fill] of [
      [undefined, "#ffffff"],
      ["#1c1c22", "#1c1c22"],
    ] as const) {
      const cfg = columns(480, values);
      if (background) cfg.style = { background };
      const { nodes } = buildChart(cfg);
      const p = plate(nodes);
      expect(p, String(background)).toBeDefined();
      expect(p!.fill).toBe(fill);
      const at = (n: SceneNode) => nodes.indexOf(n);
      // Over the columns, under its number.
      expect(at(p!)).toBeGreaterThan(Math.max(...bars(nodes).map(at)));
      expect(at(label(nodes))).toBeGreaterThan(at(p!));
      const ink = tightBox(label(nodes));
      expect(p!.x).toBeLessThanOrEqual(ink.x);
      expect(p!.y).toBeLessThanOrEqual(ink.y);
      expect(p!.y + p!.h).toBeGreaterThanOrEqual(ink.y + ink.h);
    }
  });

  it("steps clear of the first point's number on a line chart", () => {
    const { nodes } = buildChart({
      kind: "line",
      width: 320,
      height: 220,
      data: {
        categories: ["J", "F", "M", "A", "M", "J"],
        series: [{ name: "S", values: [942, 521, 562, 517, 838, 597] }],
      },
      decorations: { valueAxis: true, segmentLabels: true, ...line(950) },
    } as ChartConfig);
    const number = tightBox(label(nodes));
    const texts = nodes.filter((n): n is TextNode => n.kind === "text" && n.name !== "value-line-label-0");
    expect(texts.map((t) => t.text)).toContain("942");
    expect(texts.filter((t) => overlaps(tightBox(t), number)).map((t) => t.text)).toEqual([]);
  });

  it.each([
    [640, 360, 12],
    [960, 540, 18],
    [480, 300, 10],
  ])("a wide number stays by its line, and the first total steps off the line, at %sx%s", (width, height, fontSize) => {
    const { nodes } = buildChart({
      kind: "stacked",
      width,
      height,
      title: "Net sales, DKK",
      style: { fontSize },
      data: {
        categories: ["2021", "2022", "2023", "2024", "2025", "2026"],
        series: [
          { name: "Product", values: [12.4e6, 13.1e6, 14.8e6, 15.2e6, 16.1e6, 17.3e6] },
          { name: "Services", values: [3.1e6, 3.4e6, 3.9e6, 4.3e6, 4.7e6, 5.2e6] },
        ],
      },
      decorations: { totals: true, segmentLabels: true, valueLines: [{ mode: "value", value: 16e6 }] },
    } as ChartConfig);
    const at = (nodes.find((n) => n.name === "value-line-0") as LineNode).y1;
    const number = tightBox(label(nodes));
    expect(Math.abs(at - (number.y + number.h))).toBeLessThan(fontSize * 0.5);
    const texts = nodes.filter((n): n is TextNode => n.kind === "text" && n.name !== "value-line-label-0");
    expect(texts.filter((t) => overlaps(tightBox(t), number)).map((t) => t.text)).toEqual([]);
    const total = tightBox(texts.find((t) => t.name === "total-0")!);
    expect(at > total.y && at < total.y + total.h).toBe(false);
  });
});
