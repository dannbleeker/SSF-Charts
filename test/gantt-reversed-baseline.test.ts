import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";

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

describe("a gantt baseline typed end-before-start", () => {
  it("is drawn over the same span as the one typed the right way round", () => {
    const fwd = ghost(gantt(12, 28), 0);
    const rev = ghost(gantt(28, 12), 0);
    expect(fwd, "forward ghost").toBeTruthy();
    expect(rev, "reversed ghost").toBeTruthy();
    expect(rev.x).toBeCloseTo(fwd.x, 6);
    expect(rev.w).toBeCloseTo(fwd.w, 6);
  });
});
