import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { RectNode, SceneNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/** The bars' axis ended at its own round number, so the line's first point fell inside the first bar, often on its number. */
const pareto = (values: number[], more: Partial<ChartConfig> = {}): SceneNode[] =>
  buildChart({
    kind: "combo",
    pareto: true,
    width: 480,
    height: 300,
    data: { categories: values.map((_, i) => `C${i}`), series: [{ name: "Count", values }] },
    decorations: { valueAxis: true, segmentLabels: true, totals: true },
    ...more,
  } as ChartConfig).nodes;
const line = (nodes: SceneNode[]) =>
  nodes.filter((n) => n.kind === "line" && /^combo-line-/.test(n.name ?? "") && n.y1 !== n.y2) as Extract<
    SceneNode,
    { kind: "line" }
  >[];
const firstBar = (nodes: SceneNode[]) =>
  nodes.filter((n): n is RectNode => n.kind === "rect" && /^seg/.test(n.name ?? "")).sort((a, b) => b.h - a.h)[0];

describe("a Pareto's cumulative line", () => {
  it("starts at the top of the first bar, whatever its share", () => {
    for (const values of [
      [48, 22, 14, 9, 7],
      [8, 3, 2, 1, 1],
      [300, 40, 20],
      [0.4, 0.2, 0.1],
    ]) {
      const nodes = pareto(values);
      expect(Math.max(...line(nodes).map((l) => Math.max(l.y1, l.y2))), String(values)).toBeCloseTo(
        firstBar(nodes).y,
        1,
      );
    }
  });

  it("leaves an axis the author set, and one with a negative bar", () => {
    const top = (nodes: SceneNode[]) => firstBar(nodes).h;
    const set = pareto([48, 22, 14, 9, 7], { scale: { max: 50 } });
    expect(top(set)).toBeGreaterThan(top(pareto([48, 22, 14, 9, 7])) * 1.5);
    expect(() => pareto([48, 22, -5])).not.toThrow();
  });
});
