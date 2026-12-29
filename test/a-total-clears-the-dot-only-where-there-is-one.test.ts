/** A total stands clear of a dot's radius where the chart draws dots, and only there. */
import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { SceneNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

const data = {
  categories: ["A", "B"],
  series: [
    { name: "S", values: [100, 40] },
    { name: "T", values: [20, 10] },
  ],
};
const chart = (over: Partial<ChartConfig>, barStyle: "bar" | "dot"): SceneNode[] =>
  buildChart({
    kind: "stacked",
    width: 480,
    height: 300,
    data,
    decorations: { totals: true, segmentLabels: false, barStyle },
    ...over,
  }).nodes;
const totals = (nodes: SceneNode[]) =>
  nodes.filter((n): n is TextNode => n.kind === "text" && !!n.name?.startsWith("total-"));

describe("a total and the dot under it", () => {
  it.each([false, true])("a stack draws bars, so `barStyle` moves no total (sideways: %s)", (horizontal) => {
    expect(totals(chart({ horizontal }, "dot"))).toEqual(totals(chart({ horizontal }, "bar")));
  });

  it("the tallest dot's total keeps the size of the others on a chart with no title", () => {
    const sizes = totals(chart({ kind: "clustered", height: 200 }, "dot")).map((t) => t.fontSize);
    expect(new Set(sizes).size).toBe(1);
    expect(sizes[0]).toBe(totals(chart({ kind: "clustered", height: 200 }, "bar"))[0].fontSize);
  });

  it("a sideways dot's total starts past the dot though no label stands beside it", () => {
    const nodes = chart({ kind: "clustered", horizontal: true }, "dot");
    const dots = nodes.filter((n) => n.kind === "ellipse") as Extract<SceneNode, { kind: "ellipse" }>[];
    const right = Math.max(...dots.map((d) => d.cx + d.rx));
    const [first] = totals(nodes);
    expect(first.x).toBeGreaterThanOrEqual(right);
  });
});
