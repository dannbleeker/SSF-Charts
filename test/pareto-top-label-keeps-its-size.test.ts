import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

const pareto = (width: number, height: number, title?: string): ChartConfig => ({
  kind: "clustered",
  pareto: true,
  width,
  height,
  ...(title ? { title } : {}),
  data: {
    categories: ["Cracks", "Dents", "Scratches", "Chips", "Other"],
    series: [{ name: "Defects", values: [48, 27, 14, 8, 3] }],
  },
});

describe("an untitled Pareto's last cumulative label", () => {
  it.each([
    [480, 300],
    [720, 405],
    [960, 540],
    [320, 200],
  ])("is as large as the others and inside the canvas at %i x %i", (w, h) => {
    const labels = buildChart(pareto(w, h)).nodes.filter(
      (n): n is TextNode => n.kind === "text" && !!n.name?.startsWith("combo-label-0-"),
    );
    expect(labels.map((l) => l.text)).toContain("100%");
    // The line ends at 100%, the plot top: the label above it used to take the 8pt over the plot, 6pt type.
    expect(new Set(labels.map((l) => l.fontSize)).size, "one size for every point").toBe(1);
    expect(Math.min(...labels.map((l) => l.y)), "inside the canvas").toBeGreaterThanOrEqual(0);
  });

  it.each([
    { secondaryAxis: true },
    { combo: { columns: "waterfall" }, secondaryAxis: true },
    { combo: { lineAxes: "independent" } },
  ] as Partial<ChartConfig>[])("and so is any line's on an axis of its own: %j", (own) => {
    const labels = buildChart({
      kind: "combo",
      width: 480,
      height: 300,
      data: {
        categories: ["Q1", "Q2", "Q3", "Q4"],
        series: [
          { name: "Revenue", values: [120, 135, 150, 170] },
          { name: "Margin", type: "line", values: [10, 15, 18, 20] },
        ],
      },
      ...own,
    }).nodes.filter((n): n is TextNode => n.kind === "text" && !!n.name?.startsWith("combo-label-0-"));
    expect(labels).toHaveLength(4);
    expect(new Set(labels.map((l) => l.fontSize)).size).toBe(1);
    expect(Math.min(...labels.map((l) => l.y))).toBeGreaterThanOrEqual(0);
  });

  it("leaves a titled Pareto's plot where it was", () => {
    const top = (cfg: ChartConfig) =>
      buildChart({ ...cfg, scale: { max: 50 } }).nodes.find((n) => n.name === "seg-0-0") as { y: number };
    expect(top(pareto(480, 300, "Defects")).y).toBeCloseTo(40.08, 1);
  });
});
