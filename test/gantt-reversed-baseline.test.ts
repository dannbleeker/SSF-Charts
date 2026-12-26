import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

const gantt = (baseStart: number, baseEnd: number) =>
  buildChart({
    kind: "gantt",
    width: 640,
    height: 360,
    data: {
      categories: ["A", "B"],
      series: [
        { name: "Start", values: [10, 20] },
        { name: "End", values: [30, 40] },
        { name: "Baseline Start", values: [baseStart, 22] },
        { name: "Baseline End", values: [baseEnd, 38] },
      ],
    },
  } as any).nodes as any[];
const ghost = (nodes: any[], c: number) => nodes.find((n) => n.name === `gantt-baseline-${c}`);

const ganttOf = (starts: number[], ends: number[], rows: Record<string, (number | null)[]>) =>
  buildChart({
    kind: "gantt",
    width: 480,
    height: 200,
    data: {
      categories: ["A", "B"],
      series: [
        { name: "Start", values: starts },
        { name: "End", values: ends },
        ...Object.entries(rows).map(([name, values]) => ({ name, values })),
      ],
    },
  } as ChartConfig).nodes;

describe("a gantt baseline typed end-before-start", () => {
  it("is drawn over the same span as the one typed the right way round", () => {
    const fwd = ghost(gantt(12, 28), 0);
    const rev = ghost(gantt(28, 12), 0);
    expect(fwd, "forward ghost").toBeTruthy();
    expect(rev, "reversed ghost").toBeTruthy();
    expect(rev.x).toBeCloseTo(fwd.x, 6);
    expect(rev.w).toBeCloseTo(fwd.w, 6);
  });

  it("a one-day plan is drawn, as a one-day task is", () => {
    const nodes = ganttOf([45000, 45020], [45010, 45020], {
      "Baseline Start": [45000, 45012],
      "Baseline End": [45010, 45012],
    });
    const ghost = nodes.find((n) => n.name === "gantt-baseline-1");
    expect(ghost?.kind === "rect" && ghost.w).toBeGreaterThan(0);
  });

  it("the arrow of a dependency leaves the right end of a bar typed end before start", () => {
    const at = (start: number, end: number) => {
      const nodes = ganttOf([start, 45040], [end, 45050], { After: [null, 1] });
      return (nodes.find((n) => n.name === "dep-v-1") as { x1: number }).x1;
    };
    expect(at(45030, 45010)).toBe(at(45010, 45030));
  });
});
