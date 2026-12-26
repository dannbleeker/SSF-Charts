import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { RectNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import { inkOf } from "./helpers/label-ink";

/** A grouped boxplot's legend started at the plot's left edge, on the line the value axis's title stands on: the first chip stood on the title's last letter. */
describe("a grouped boxplot's legend", () => {
  const boxplot = (width: number, height: number, fontSize: number, unit: string, horizontal = false): ChartConfig =>
    ({
      kind: "boxplot",
      width,
      height,
      horizontal,
      title: "Resolution time",
      valueAxisTitle: unit,
      style: { fontSize },
      data: {
        categories: ["North", "South", "East"],
        series: [
          ["Min", [2, 3, 1]],
          ["Q1", [3, 5, 2]],
          ["Median", [4, 7, 3]],
          ["Q3", [6, 9, 5]],
          ["Max", [8, 12, 7]],
        ].flatMap(([n, v]) =>
          [2023, 2024, 2025].map((y, i) => ({ name: `${n} | ${y}`, values: (v as number[]).map((x) => x + i) })),
        ),
      },
      decorations: { seriesLabels: true, valueAxis: true, categoryAxis: true },
    }) as ChartConfig;

  /** Does a legend chip or name share paint with the unit? */
  const legendOnUnit = (scene: ReturnType<typeof buildChart>): string[] => {
    const unit = inkOf(scene.nodes.find((n) => n.name === "value-axis-title") as TextNode);
    const hit = (b: { x0: number; x1: number; y0: number; y1: number }) =>
      unit.x0 < b.x1 && b.x0 < unit.x1 && unit.y0 < b.y1 && b.y0 < unit.y1;
    return scene.nodes.flatMap((n) => {
      if (n.kind === "rect" && /^legend-chip-/.test(n.name ?? ""))
        return hit({ x0: n.x, x1: n.x + (n as RectNode).w, y0: n.y, y1: n.y + (n as RectNode).h }) ? [n.name!] : [];
      if (n.kind === "text" && /^legend-\d+$/.test(n.name ?? "")) return hit(inkOf(n as TextNode)) ? [n.name!] : [];
      return [];
    });
  };

  it.each([
    ["Days", 960, 540, 18],
    ["Days", 480, 300, 18],
    ["Mean time to resolve (days)", 320, 200, 10],
    ["Mean time to resolve (days)", 960, 540, 18],
  ])("starts past the axis title %s at %ix%i/%ipt", (unit, w, h, fs) => {
    expect(legendOnUnit(buildChart(boxplot(w, h, fs, unit)))).toEqual([]);
  });

  it("keeps its place at the plot's edge when there is no axis title to stand clear of", () => {
    const x = (unit: string) =>
      (buildChart(boxplot(480, 300, 12, unit)).nodes.find((n) => n.name === "legend-chip-0") as RectNode).x;
    expect(x("")).toBeLessThan(x("Mean time to resolve (days)"));
  });
});
