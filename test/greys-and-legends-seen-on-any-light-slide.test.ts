import { expect, it } from "vitest";
import { buildChart, buildProcessFlow, buildTableScene, type ChartConfig, type SceneNode } from "../src/index";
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

it("the other steps are darker on a slide of about their grey, where the slide is known", () => {
  for (const slide of ["#bfbfbf", "#b3b3b3", "#a6a6a6", "#0b1f3a"]) {
    const { nodes } = buildProcessFlow(["Plan", "Build"], 1, 480, 40, slide);
    const step = nodes.find((n) => n.name === "step-0") as { fill: string };
    expect(contrastRatio(step.fill, slide), slide).toBeGreaterThan(1.24);
  }
});

it("a table is drawn in the text colours of the charts beside it", () => {
  const chartStyle = { text: "#f2f2f2", mutedText: "#b8b8c0" };
  const cells = [
    ["Region", "Q1"],
    ["North", "[flat] 12"],
  ];
  const inks = (style?: "grid") =>
    buildTableScene(cells, 300, { chartStyle, style }).nodes.flatMap((n) =>
      n.kind === "text" ? [n.color] : n.kind === "line" ? [n.stroke] : n.kind === "arrowhead" ? [n.fill] : [],
    );
  expect(new Set(inks())).toEqual(new Set(["#f2f2f2", "#b8b8c0"]));
  // A grid table has light cells of its own.
  expect(inks("grid")).not.toContain("#f2f2f2");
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

it("a tile map too small for its bars is a plain map, with the plain map's key", () => {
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
    [false, true],
  ]);
});

it("a key too tall for a tile map's room is drawn smaller, and the bars are not left without one", () => {
  const categories = ["DK", "SE", "DE", "RU", "PT", "IS", "CY", "MT"];
  const names = ["Revenue 2023", "Revenue 2024", "Revenue 2025", "Forecast 2026", "Budget 2026", "Target 2027"];
  const { nodes } = buildChart({
    kind: "tilemap",
    width: 480,
    height: 240,
    title: "Revenue by market",
    map: "europe",
    tilemap: { glyph: "bars" },
    data: { categories, series: names.map((name) => ({ name, values: categories.map((_, i) => i + 1) })) },
  } as ChartConfig);
  expect(named(nodes, /^glyph-/).length).toBeGreaterThan(0);
  expect(named(nodes, /^legend-\d/).length).toBe(names.length);
});
