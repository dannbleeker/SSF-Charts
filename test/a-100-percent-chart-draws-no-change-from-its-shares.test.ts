import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

const chart = (series: number[][], extra: Partial<ChartConfig["data"]>, decorations: ChartConfig["decorations"]) =>
  buildChart({
    kind: "stacked100",
    width: 480,
    height: 300,
    data: { categories: ["2024", "2025"], series: series.map((values, i) => ({ name: `s${i}`, values })), ...extra },
    decorations,
  }).nodes;
const text = (nodes: ReturnType<typeof chart>, name: string) => {
  const n = nodes.find((m) => m.name === name);
  return n?.kind === "text" ? n.text : undefined;
};

describe("a 100% chart whose columns do not reach one height", () => {
  const short = [
    [30, 30],
    [20, 20],
  ];

  it("draws no difference arrow between two shares, only the caption", () => {
    const nodes = chart(short, { hundredPercent: [100, null] }, { difference: { from: 0, to: 1 } });
    expect(nodes.filter((n) => /^diff-(?:line|head|level)/.test(n.name ?? ""))).toEqual([]);
    expect(text(nodes, "diff-label")).toBe("0%");
  });

  it("lays the growth arrow level", () => {
    const nodes = chart(short, { hundredPercent: [100, null] }, { cagr: { from: 0, to: 1 } });
    const line = nodes.find((n) => n.name === "cagr-line");
    expect(line?.kind === "line" && line.y1 === line.y2).toBe(true);
  });

  it("reads an all-negative column's total", () => {
    const nodes = chart(
      [
        [30, -30],
        [20, -40],
      ],
      {},
      { difference: { from: 0, to: 1 } },
    );
    expect(text(nodes, "diff-label")).toBe("-240%");
  });
});
