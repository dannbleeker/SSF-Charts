import { expect, it } from "vitest";
import { buildChart, buildProcessFlow, type ChartConfig, type SceneNode } from "../src/index";
import { contrastRatio } from "../src/core/color";
import { resolveStyle } from "../src/core/style";

const named = (nodes: SceneNode[], re: RegExp) => nodes.filter((n) => re.test(n.name ?? ""));

it("the axis is seen on a mid-grey slide, and stands out more than the gridlines", () => {
  for (const background of ["#ffffff", "#d9d9d9", "#bfbfbf", "#a6a6a6", "#969696", "#808080"]) {
    const { axis, gridline, mutedText } = resolveStyle({ background });
    expect(contrastRatio(mutedText, background), background).toBeGreaterThan(3);
    expect(contrastRatio(axis, background), background).toBeGreaterThan(1.5);
    expect(contrastRatio(axis, background), background).toBeGreaterThan(contrastRatio(gridline, background));
  }
  expect(resolveStyle({ background: "#a6a6a6", axis: "#a5a49e" }).axis).toBe("#a5a49e");
});

it("a step of a process flow that is not the active one is seen on a light grey slide", () => {
  const step = buildProcessFlow(["Plan", "Build", "Ship"], 1).nodes.find((n) => n.name === "step-0") as {
    fill: string;
  };
  for (const slide of ["#ffffff", "#f5f0e1", "#e7e6e6", "#d9d9d9"])
    expect(contrastRatio(step.fill, slide), slide).toBeGreaterThan(1.2);
});

const grouped = (o: Partial<ChartConfig> = {}): ChartConfig => ({
  kind: "boxplot",
  width: 420,
  height: 280,
  title: "Delivery days",
  decorations: { gridlines: true, valueAxis: true, categoryAxis: true, seriesLabels: true },
  data: {
    categories: ["North", "South"],
    series: ["Plan", "Actual"].flatMap((g) =>
      [
        ["Min", 2, 3],
        ["Q1", 4, 6],
        ["Median", 6, 9],
        ["Q3", 9, 12],
        ["Max", 14, 20],
      ].map(([row, ...values]) => ({ name: `${row} | ${g}`, values: values as number[] })),
    ),
  },
  ...o,
});

it("the legend of a grouped box plot stands clear of the top gridline and the whiskers", () => {
  for (const title of ["Delivery days", ""])
    for (const horizontal of [false, true]) {
      const { nodes } = buildChart(grouped({ title, horizontal }));
      const chips = named(nodes, /^legend-\d+$/) as { y: number; h: number }[];
      expect(chips.length).toBeGreaterThan(1);
      const foot = Math.max(...chips.map((c) => c.y + c.h));
      const lines = named(nodes, /^(grid|whisker|cap)-/) as { y1: number; y2: number }[];
      expect(lines.length).toBeGreaterThan(4);
      expect(Math.min(...lines.flatMap((l) => [l.y1, l.y2]))).toBeGreaterThan(foot);
    }
});

it("a tile map too small for its bars has no legend for them", () => {
  const map = (fontSize: number) =>
    buildChart({
      kind: "tilemap",
      width: 480,
      height: 300,
      style: { fontSize },
      tilemap: { map: "europe", glyph: "bars" },
      data: { categories: ["DK", "SE", "DE"], series: ["a", "b", "c"].map((name) => ({ name, values: [1, 2, 3] })) },
    } as ChartConfig).nodes;
  const counts = [10, 18].map((fs) => [named(map(fs), /^glyph-/).length > 0, named(map(fs), /^legend-/).length > 0]);
  expect(counts).toEqual([
    [true, true],
    [false, false],
  ]);
});
