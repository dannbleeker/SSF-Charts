import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

/**
 * A callout that names no series points at the highest mark of its category. A line drawn below zero published the zero line there, and
 * a sparkline and a bump chart the top of the plot.
 */
const base = { width: 480, height: 300 };
const net = { categories: ["Q1", "Q2", "Q3", "Q4"], series: [{ name: "Net", values: [5, -8, 3, -2] }] };
const ranks = {
  categories: ["Q1", "Q2", "Q3", "Q4"],
  series: [
    { name: "A", values: [1, 3, 2, 1] },
    { name: "B", values: [2, null, 3, 2] },
  ],
};

function tailAndPoints(cfg: Partial<ChartConfig>, callout: object): { tail: number; ys: number[] } {
  const config = { ...base, kind: "line", ...cfg } as ChartConfig;
  config.decorations = { ...config.decorations, callouts: [{ text: "Here", category: 1, ...callout }] };
  const { nodes } = buildChart(config);
  const tail = nodes.find((n) => n.name === "callout-tail-0");
  if (tail?.kind !== "line") throw new Error("no tail");
  const ys = nodes.flatMap((n) =>
    n.kind === "line" && Math.abs(n.x2 - tail.x2) < 0.6 && /^(line|spark|bump)-0-/.test(n.name ?? "") ? [n.y2] : [],
  );
  return { tail: Math.max(tail.y1, tail.y2), ys };
}

it.each([
  ["a line below zero", { data: net }, {}],
  ["a line with no value above zero", { data: { ...net, series: [{ name: "Net", values: [-5, -8.4, -3, -6] }] } }, {}],
  ["a sparkline", { data: net, decorations: { sparkline: true } }, {}],
  ["a bump chart", { data: ranks, decorations: { bump: true } }, {}],
  ["a bump chart, its series named", { data: ranks, decorations: { bump: true } }, { series: 0 }],
])("%s", (_, cfg, callout) => {
  const { tail, ys } = tailAndPoints(cfg as Partial<ChartConfig>, callout);
  expect(ys).toHaveLength(1);
  expect(Math.abs(tail - ys[0])).toBeLessThan(8);
});
