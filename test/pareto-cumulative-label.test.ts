import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import type { TextNode } from "../src/core/scene";

const names = (labels?: object) =>
  buildChart({
    kind: "clustered",
    pareto: true,
    width: 640,
    height: 360,
    labels,
    data: { categories: ["A", "B", "C", "D"], series: [{ name: "Cost", values: [400, 250, 120, 30] }] },
    decorations: { valueAxis: true, categoryAxis: true, segmentLabels: true, seriesLabels: true },
  } as unknown as ChartConfig)
    .nodes.filter((n): n is TextNode => n.kind === "text")
    .map((n) => n.text);

describe("the Pareto line's name is the caller's word", () => {
  it("defaults to Cumulative %", () => {
    expect(names().some((t) => t.includes("Cumulative %"))).toBe(true);
  });
  it("labels.cumulative replaces it", () => {
    const t = names({ cumulative: "Kumuleret" });
    expect(t.some((s) => s.includes("Kumuleret"))).toBe(true);
    expect(t.some((s) => s.includes("Cumulative"))).toBe(false);
  });
});
