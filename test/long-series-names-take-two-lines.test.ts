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
