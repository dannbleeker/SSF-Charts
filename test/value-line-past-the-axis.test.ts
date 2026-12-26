import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { LineNode, SceneNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/**
 * A value line past the axis was drawn ON its last tick: a target of 2,000 over columns of 610 lay on the gridline of 800, and
 * 800 and 860 lay on one line with their numbers through each other. The axis now holds the lines, unless the author pinned it.
 */
const chart = (kind: ChartConfig["kind"], at: number[], more: Partial<ChartConfig> = {}): SceneNode[] =>
  buildChart({
    kind,
    data: {
      categories: ["North", "South", "East", "West"],
      series: [
        { name: "2023", values: [300, 380, 610, 450] },
        { name: "2024", values: [320, 400, 560, 430] },
      ],
    },
    decorations: { valueAxis: true, valueLines: at.map((value) => ({ mode: "value" as const, value })) },
    width: 480,
    height: 300,
    ...more,
  } as ChartConfig).nodes;
const heights = (nodes: SceneNode[]) =>
  nodes.filter((n): n is LineNode => n.kind === "line" && /^value-line-\d+$/.test(n.name ?? "")).map((n) => n.y1);
/** The height of a value on the axis drawn, read off two of its tick numbers. */
function onAxis(nodes: SceneNode[]): (v: number) => number {
  const ticks = nodes
    .filter((n): n is TextNode => n.kind === "text" && /^value-axis$/.test(n.name ?? "") && !!n.text)
    .map((n) => ({ v: Number(n.text.replace(/,/g, "")), y: n.y + n.h / 2 }));
  const [a, b] = ticks;
  return (v) => a.y + ((v - a.v) / (b.v - a.v)) * (b.y - a.y);
}

describe("a value line past the axis", () => {
  it.each(["clustered", "stacked", "line", "area", "combo", "waterfall", "boxplot"] as const)(
    "stands at its own value, above and below (%s)",
    (kind) => {
      for (const at of [[800, 860], [2000, 2600], [-300], [-100, 5000]]) {
        const nodes = chart(kind, at);
        const y = onAxis(nodes);
        heights(nodes).forEach((h, i) => expect(Math.abs(h - y(at[i])), `${kind} ${at[i]}`).toBeLessThan(2));
      }
    },
  );
  it("a logarithmic axis reaches it too", () => {
    const [low, high] = heights(chart("clustered", [2000, 20000], { logScale: true }));
    expect(low - high).toBeGreaterThan(20);
  });
  it("control: a line inside the axis changes nothing, and a pinned axis stays as it is", () => {
    const rest = (nodes: SceneNode[]) => nodes.filter((n) => !/^value-line/.test(n.name ?? ""));
    expect(rest(chart("clustered", [500]))).toEqual(rest(chart("clustered", [])));
    const scale = { max: 700 };
    expect(rest(chart("clustered", [900], { scale }))).toEqual(rest(chart("clustered", [], { scale })));
  });

  it("a line under a logarithmic axis makes the axis longer downwards", () => {
    const { nodes } = buildChart({
      kind: "clustered",
      width: 480,
      height: 300,
      logScale: true,
      data: { categories: ["a", "b"], series: [{ name: "S", values: [300, 610] }] },
      decorations: { valueAxis: true, valueLines: [{ mode: "value", value: 50 }] },
    } as ChartConfig);
    const at = nodes.find((n) => n.name === "value-line-0") as { y1: number };
    const foot = Math.max(...nodes.map((n) => (n.kind === "rect" && /^seg-/.test(n.name ?? "") ? n.y + n.h : 0)));
    expect(at.y1).toBeLessThan(foot - 20);
  });
});
