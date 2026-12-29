import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { textWidth, type TextNode } from "../src/core/scene";
import type { ChartConfig, ChartKind } from "../src/core/types";

/** A name too wide for the right margin shrank to about 6 pt on one line, where two lines of a readable size fit. */
const LONG = [
  "Online marketplace and wholesale",
  "Own retail stores in Denmark",
  "Franchise",
  "Outlet and clearance channels",
];
const names = (kind: ChartKind, series = LONG, width = 300, height = 220): TextNode[] =>
  buildChart({
    kind,
    width,
    height,
    data: { categories: ["2023", "2024"], series: series.map((name, i) => ({ name, values: [10 + i, 12 + i] })) },
    decorations: { seriesLabels: true },
  } as ChartConfig).nodes.filter((n): n is TextNode => n.kind === "text" && /^series-label/.test(n.name ?? ""));

describe("series names in the right margin", () => {
  it.each(["stacked", "clustered", "line", "area"] as ChartKind[])(
    "%s: break over two lines and stay readable",
    (kind) => {
      const drawn = names(kind);
      expect(drawn).toHaveLength(4);
      expect(drawn.map((n) => n.text.split("\n").join(" ")).sort()).toEqual([...LONG].sort());
      for (const n of drawn) {
        expect(n.fontSize).toBeGreaterThanOrEqual(7.5);
        for (const l of n.text.split("\n")) expect(textWidth(l, n.fontSize)).toBeLessThanOrEqual(n.w + 0.01);
      }
      const rows = [...drawn].sort((a, b) => a.y - b.y);
      rows.slice(1).forEach((n, i) => expect(n.y).toBeGreaterThanOrEqual(rows[i].y + rows[i].h - 3));
    },
  );

  it("keep their first line on the canvas beside the top of a chart without a title", () => {
    const { nodes } = buildChart({
      kind: "stacked",
      width: 480,
      height: 300,
      style: { fontSize: 18 },
      data: {
        categories: ["a", "b"],
        series: [
          { name: "Products", values: [80, 100] },
          { name: "Net revenue after returns", values: [0, 0] },
        ],
      },
      decorations: { seriesLabels: true, valueAxis: true, totals: false },
    } as ChartConfig);
    const name = nodes.find((n) => n.kind === "text" && n.text.includes("\n")) as TextNode;
    expect(name.text).toContain("Net");
    expect(name.y).toBeGreaterThanOrEqual(0);
  });

  it("stay on one line where they fit, and where there is no space to break at", () => {
    expect(names("stacked", ["Online", "Own retail"], 480, 300).every((n) => !n.text.includes("\n"))).toBe(true);
    expect(names("stacked", ["Supercalifragilisticexpialidocious", "B"]).every((n) => !n.text.includes("\n"))).toBe(
      true,
    );
  });

  it("stay on one line in a chart too low for two", () => {
    const many = Array.from({ length: 12 }, (_, i) => `Online marketplace number ${i}`);
    expect(names("stacked", many, 300, 160).every((n) => !n.text.includes("\n"))).toBe(true);
  });
});
