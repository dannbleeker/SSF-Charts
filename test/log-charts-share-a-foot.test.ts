// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { buildChart, valueExtent } from "../src/core/chart";
import type { SceneNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import { rescaleCharts } from "../src/taskpane/same-scale";

/** A logarithmic axis starts at the power of ten under its own smallest value, so charts that shared only a maximum did not compare. */
const chart = (values: number[], more: Partial<ChartConfig> = {}): ChartConfig =>
  ({
    kind: "clustered",
    logScale: true,
    width: 480,
    height: 300,
    data: { categories: values.map((_, i) => `C${i}`), series: [{ name: "S", values }] },
    decorations: { valueAxis: true },
    ...more,
  }) as ChartConfig;

const same = (cfgs: ChartConfig[]) =>
  rescaleCharts(
    cfgs.map((cfg, i) => ({
      target: { slideId: `s${i}`, shapeId: `a${i}`, left: 0, top: 0 },
      cfg: structuredClone(cfg),
      extent: valueExtent(cfg)!,
    })),
  ).rescaled;
const ticks = (nodes: SceneNode[]) =>
  nodes.flatMap((n) => (n.kind === "text" && n.name === "value-axis" ? [n.text] : [])).join(" ");

describe("logarithmic charts on one scale", () => {
  it("Same scale gives them one foot, and the next run knows it for its own", () => {
    const first = same([chart([10, 300, 10000]), chart([1, 20, 100])]);
    expect(first.map((r) => r.cfg.scale)).toEqual([
      { min: 0.1, max: 10000, autoMin: 0.1, autoMax: 10000 },
      { min: 0.1, max: 10000, autoMin: 0.1, autoMax: 10000 },
    ]);
    expect(ticks(first[0].scene.nodes)).toContain("0.1 ");
    expect(ticks(first[0].scene.nodes)).toBe(ticks(first[1].scene.nodes));
    const next = same([first[0].cfg, chart([20, 100])]);
    expect(next.map((r) => r.cfg.scale?.min)).toEqual([1, 1]);
  });

  it("a foot the user set is kept as theirs, and a linear chart beside them still starts at zero", () => {
    const [a, b, c] = same([
      chart([20, 300], { scale: { min: 0.01 } }),
      chart([20, 100]),
      chart([5], { logScale: false }),
    ]);
    expect([a, b, c].map((r) => r.cfg.scale?.min)).toEqual([0.01, 0.01, undefined]);
    // The chart whose foot it is keeps it as its user's; the one beside it was given it, and follows the data again.
    expect([a, b].map((r) => (r.cfg.scale as { autoMin?: number }).autoMin)).toEqual([undefined, 0.01]);
  });

  it("small multiples share it too", () => {
    const { nodes } = buildChart(
      chart([], {
        multiples: { columns: 2 },
        data: {
          categories: ["a", "b"],
          series: [
            { name: "A", values: [300, 10000] },
            { name: "B", values: [2, 300] },
          ],
        },
      } as Partial<ChartConfig>),
    );
    const top = (p: number, c: number) => {
      const bar = nodes.find((n) => n.kind === "rect" && n.name === `p${p}-seg-0-${c}`) as { y: number };
      return bar.y;
    };
    expect(top(0, 0)).toBeCloseTo(top(1, 1), 6);
  });
});
