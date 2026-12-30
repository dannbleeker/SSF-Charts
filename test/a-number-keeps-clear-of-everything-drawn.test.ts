import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { overlaps, tightBox, type Box } from "../src/core/collide";
import { lineMeetsBox } from "../src/core/layout/line-labels";
import { sampleConfig } from "../src/core/samples";
import type { SceneNode, TextNode } from "../src/core/scene";
import type { ChartConfig, Series } from "../src/core/types";

const combo = (categories: string[], series: Series[], extra: Partial<ChartConfig>): ChartConfig => ({
  kind: "combo",
  width: 480,
  height: 300,
  data: { categories, series },
  decorations: { segmentLabels: true },
  ...extra,
});

const lines = (
  series: [string, number[]][],
  size: [number, number, number],
  extra: Partial<ChartConfig> = {},
): ChartConfig => ({
  kind: "line",
  width: size[0],
  height: size[1],
  style: { fontSize: size[2] },
  data: {
    categories: series[0][1].map((_, i) => `Q${i + 1}`),
    series: series.map(([name, values]) => ({ name, values })),
  },
  decorations: { segmentLabels: true },
  ...extra,
});

const texts = (nodes: SceneNode[]) => nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text);
const named = (nodes: SceneNode[], name: string) => texts(nodes).find((t) => t.name === name);
/** The digits of a number, without the air of its line box. */
const ink = (t: TextNode): Box => {
  const b = tightBox(t);
  return { x: b.x + 1, y: b.y + b.h * 0.2, w: b.w - 2, h: b.h * 0.6 };
};

describe("a number moved off the zero line", () => {
  it("does not land on a target tick", () => {
    const nodes = buildChart(
      lines(
        [
          ["S0", [44, 64, 43, 3]],
          ["S1", [32, -44, -27, 67]],
          ["S2", [6, -16, 51, 14]],
          ["Target", [-47, -26, 5, 27]],
        ],
        [640, 240, 12],
      ),
    ).nodes;
    const number = ink(named(nodes, "label-2-1")!);
    const ticks = nodes.filter((n) => n.kind === "line" && /^target-/.test(n.name ?? ""));
    expect(ticks.filter((n) => n.kind === "line" && lineMeetsBox(n, number))).toEqual([]);
  });
});

describe("a line's number is not left out where it has room", () => {
  it("stands over its point on a sideways chart", () => {
    const cfg = lines(
      [
        ["A", [80, 3, 60]],
        ["B", [40, 1, 50]],
      ],
      [480, 300, 10],
      { horizontal: true },
    );
    expect(named(buildChart(cfg).nodes, "label-1-1")?.text).toBe("1");
  });

  it("stays under its point where a combo's higher line stands over it", () => {
    const nodes = buildChart(
      combo(
        ["2022", "2023", "2024"],
        [
          { name: "Sales", values: [3, -10, -20] },
          { name: "Plan", type: "line", values: [29, -13, -5] },
          { name: "Last", type: "line", values: [-40, 73, -3] },
        ],
        {},
      ),
    ).nodes;
    expect(named(nodes, "combo-label-1-2")?.text).toBe("-3");
    expect(named(nodes, "combo-label-0-2")!.y).toBeGreaterThan(named(nodes, "combo-label-1-2")!.y);
  });

  it("is not printed under the difference caption", () => {
    const plain = sampleConfig("combo");
    const nodes = buildChart({
      ...plain,
      width: 360,
      height: 240,
      style: { fontSize: 18 },
      decorations: {
        ...plain.decorations,
        totals: true,
        valueAxis: true,
        seriesLabels: true,
        difference: { from: 0, to: 2 },
        callouts: [{ text: "New contract signed", category: 2 }],
      },
    }).nodes;
    const caption = tightBox(named(nodes, "diff-label")!);
    const numbers = texts(nodes).filter((t) => /^combo-label-/.test(t.name ?? ""));
    expect(numbers.filter((t) => overlaps(ink(t), caption)).map((t) => t.text)).toEqual([]);
  });
});

describe("a column total a callout's bubble has nowhere to leave", () => {
  it("goes up over the bubble", () => {
    const nodes = buildChart({
      kind: "stacked",
      width: 640,
      height: 200,
      title: "Sales by region",
      data: {
        categories: [1, 2, 3, 4, 5, 6].map((i) => `Cat ${i}`),
        series: [
          { name: "Actual", values: [87, 90, 11, 54, 79, 38] },
          { name: "Plan", values: [24, 49, 40, 82, 52, 30] },
        ],
      },
      style: { fontSize: 18 },
      decorations: {
        totals: true,
        callouts: [
          { text: "New contract signed", category: 5 },
          { text: "One-off", category: 0 },
        ],
      },
    }).nodes;
    const bubbles = nodes.filter((n) => n.kind === "rect" && /^callout-box-/.test(n.name ?? ""));
    const totals = texts(nodes).filter((t) => /^total-/.test(t.name ?? ""));
    expect(totals).toHaveLength(6);
    for (const b of bubbles)
      expect(totals.filter((t) => b.kind === "rect" && overlaps(ink(t), b)).map((t) => t.text)).toEqual([]);
  });
});
