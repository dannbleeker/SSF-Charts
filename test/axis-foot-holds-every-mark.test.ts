import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { SceneNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/** A mark under the axis' foot was drawn on it, where it reads as the foot's own value. */
const nodesOf = (series: unknown[], more: object = {}): SceneNode[] =>
  buildChart({
    kind: "clustered",
    logScale: true,
    width: 480,
    height: 300,
    data: { categories: ["a", "b", "c"], series },
    decorations: { valueAxis: true, segmentLabels: true },
    ...more,
  } as ChartConfig).nodes;
const foot = (nodes: SceneNode[]) => {
  const ticks = nodes.flatMap((n) => (n.kind === "text" && n.name === "value-axis" ? [n] : []));
  return ticks.sort((a, b) => b.y - a.y)[0].text;
};
const bottom = (nodes: SceneNode[]) =>
  Math.max(...nodes.flatMap((n) => (n.kind === "rect" && /^seg/.test(n.name ?? "") ? [n.y + n.h] : [])));
const yOf = (nodes: SceneNode[], name: string) => {
  const n = nodes.find((x) => x.name === name) as { y?: number; y1?: number };
  return (n.y ?? n.y1)!;
};

describe("the foot of the value axis", () => {
  it("of a logarithmic chart goes under a target and an error bar's low end", () => {
    for (const kind of ["clustered", "line"]) {
      const s = { name: "S", values: [1500, 2000, 3000] };
      expect(foot(nodesOf([s, { name: "Target", values: [800, 1900, 2900] }], { kind }))).toBe("100");
      expect(foot(nodesOf([s, { name: "Error", values: [1450, 50, 100] }], { kind }))).toBe("10");
      // One that reaches zero has no place on the axis and moves nothing.
      expect(foot(nodesOf([s, { name: "Error", values: [1500, 50, 100] }], { kind }))).toBe("1,000");
      expect(foot(nodesOf([s, { name: "Target", values: [800, 1900, 2900] }], { kind, scale: { min: 1000 } }))).toBe(
        "1,000",
      );
    }
  });

  it("of a combo goes under its line, on a logarithmic axis and on one with a set maximum", () => {
    const cols = { name: "Rev", values: [10, 300, 10000] };
    const log = nodesOf([cols, { name: "L", type: "line", values: [0.5, 200, 5000] }], {
      kind: "combo",
      combo: { columns: "clustered" },
    });
    expect(foot(log)).toBe("0.1");
    expect(yOf(log, "combo-marker-0-0")).toBeLessThan(bottom(log) - 20);
    const linear = nodesOf(
      [
        { name: "Rev", values: [10, 30, 40] },
        { name: "L", type: "line", values: [-15, 20, 50] },
      ],
      {
        kind: "combo",
        logScale: false,
        scale: { max: 60 },
      },
    );
    expect(foot(linear)).toBe("-20");
  });
});
