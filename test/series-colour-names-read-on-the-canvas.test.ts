import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { contrastRatio } from "../src/core/color";
import { PALETTE } from "../src/core/style";
import type { TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/**
 * Bump, slope, sparkline, butterfly and waffle write a series' name or number straight on the canvas in the series'
 * colour. On #1b1f27 the palette's #4a3aa7 is 1.9:1, and a bright yellow on white is 1.4:1, so the name
 * could not be read. The colour is kept where it stands out (2:1) and the chart's own text colour is used where it does not.
 */
const DARK = { background: "#1b1f27", text: "#f2f1ec", mutedText: "#b6b8bd" };
const LIGHT = { background: "#ffffff", text: "#1a1a1a", mutedText: "#555555" };
const PURPLE = "#4a3aa7";
const GREEN = "#008300";
const YELLOW = "#ffd400";
const BLUE = "#5aa9ff";

const series = (colors: string[]) =>
  colors.map((color, i) => ({ name: `Series ${i + 1}`, values: [i + 1, 3 - i, 2 + i], color }));
const cats = ["2022", "2023", "2024"];

const names = (kind: string, decorations: object, colors: string[], style: object, re: RegExp): TextNode[] =>
  buildChart({
    kind,
    width: 640,
    height: 360,
    style,
    decorations,
    data: { categories: cats, series: series(colors) },
  } as unknown as ChartConfig).nodes.filter((n): n is TextNode => n.kind === "text" && re.test(n.name ?? ""));

const kinds: [string, string, object, RegExp][] = [
  ["bump", "line", { bump: true, labels: true }, /^bump-label-/],
  ["slope", "line", { slope: true }, /^slope-(left|right)-/],
];

describe("a series colour used as the ink of a name on the canvas", () => {
  it.each(kinds)(
    "%s: dark canvas takes the text colour for a colour below 2:1 and keeps the rest",
    (_n, kind, dec, re) => {
      const ts = names(kind, dec, [PURPLE, GREEN, BLUE], DARK, re);
      expect(ts.length).toBeGreaterThanOrEqual(6);
      for (const t of ts)
        expect(contrastRatio(t.color as string, DARK.background), `${t.name} ${t.color}`).toBeGreaterThanOrEqual(2);
      const inks = new Set(ts.map((t) => t.color));
      expect(inks.has(PURPLE)).toBe(false);
      expect(inks.has(GREEN)).toBe(true);
      expect(inks.has(BLUE)).toBe(true);
      expect(inks.has(DARK.text)).toBe(true);
    },
  );

  it.each(kinds)("%s: a yellow on white takes the text colour, a deep blue keeps its own", (_n, kind, dec, re) => {
    const ts = names(kind, dec, [YELLOW, "#1f4e9c"], LIGHT, re);
    for (const t of ts) expect(contrastRatio(t.color as string, "#ffffff"), t.name).toBeGreaterThanOrEqual(2);
    expect(ts.some((t) => t.color === YELLOW)).toBe(false);
    expect(ts.some((t) => t.color === "#1f4e9c")).toBe(true);
  });

  it("CONTROL: the built-in palette keeps its colours on white", () => {
    const colors = PALETTE.slice(0, 5);
    const inks = names("line", { bump: true }, colors, LIGHT, /^bump-label-l-/).map((t) => t.color);
    expect(inks).toEqual(colors);
  });

  it("butterfly: the flank headings", () => {
    const ts = names("butterfly", {}, [PURPLE, YELLOW], DARK, /^header-/);
    expect(ts).toHaveLength(2);
    for (const t of ts) expect(contrastRatio(t.color as string, DARK.background), t.name).toBeGreaterThanOrEqual(2);
    expect(ts[0].color).toBe(DARK.text);
  });

  it("sparkline: the number at the end of the line", () => {
    expect(names("line", { sparkline: true }, [PURPLE], DARK, /^spark-end-/).map((t) => t.color)).toEqual([DARK.text]);
    expect(names("line", { sparkline: true }, [BLUE], DARK, /^spark-end-/).map((t) => t.color)).toEqual([BLUE]);
  });

  it("waffle: the big percentage of a single category", () => {
    const cfg = {
      kind: "waffle",
      width: 640,
      height: 360,
      style: DARK,
      data: { categories: ["Done"], series: [{ name: "Share", values: [64], colors: [PURPLE] }] },
    } as unknown as ChartConfig;
    const big = buildChart(cfg).nodes.find((n): n is TextNode => n.name === "waffle-big-pct");
    expect(big?.color).toBe(DARK.text);
  });
});
