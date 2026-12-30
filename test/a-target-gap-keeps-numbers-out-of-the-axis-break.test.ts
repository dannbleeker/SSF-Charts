import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

const cfg = {
  kind: "waterfall",
  width: 720,
  height: 400,
  data: {
    categories: ["C0", "C1", "C2", "C3", "C4", "C5", "C6", "C7"],
    series: [
      { name: "S0", values: [0, null, 20, 0, 40, 100, 40, 20] },
      { name: "S1", values: [250, 1, -1, -5, null, 1, -40, 5] },
      { name: "S2", values: [1, null, 5, 1, 40, -100, 250, 0] },
      { name: "Target", values: [null, 5, 20, -100, 100, 100, -100, 40] },
    ],
  },
  decorations: { segmentLabels: true },
  waterfall: { totalIndices: [7] },
  axisBreak: { from: 30, to: 80 },
} as unknown as ChartConfig;

it("moves no number a target gap pushes aside onto the cut of a broken axis", () => {
  const nodes = buildChart(cfg).nodes;
  const cut = nodes.find((n) => n.name === "axis-break");
  if (cut?.kind !== "rect") throw new Error("no cut");
  const inCut = nodes.flatMap((n) => {
    if (n.kind !== "text" || !n.name?.startsWith("label-") || !n.text) return [];
    const middle = n.y + n.h / 2;
    return middle > cut.y - 2 && middle < cut.y + cut.h + 2 ? [`${n.name} ${n.text}`] : [];
  });
  expect(inCut).toEqual([]);
});
