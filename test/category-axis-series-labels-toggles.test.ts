import { describe, expect, it } from "vitest";
import { build, texts } from "./text-ink-overlap-helpers";

const cats = ["North", "South", "East", "West"];
const two = [
  { name: "Women", values: [4, 8, 6, 2] },
  { name: "Men", values: [3, 7, 5, 4] },
];
const names = (ns: any[], re: RegExp) => texts(ns, re).map((t) => t.text);

describe("categoryAxis:false drops the category names of every kind that prints them", () => {
  const cases: [string, Record<string, unknown>, RegExp][] = [
    ["butterfly", { kind: "butterfly", data: { categories: cats, series: two } }, /^category-/],
    ["radar", { kind: "radar", data: { categories: cats, series: two } }, /^category-/],
    [
      "radial bars",
      { kind: "radar", radar: { bars: true }, data: { categories: cats, series: [two[0]] } },
      /^category-/,
    ],
    [
      "cascade",
      {
        kind: "cascade",
        data: { categories: ["Total", "Won", "Lost"], series: [{ name: "v", values: [100, 60, 20] }] },
      },
      /^stage-label-\d+-0$/,
    ],
  ];
  for (const [label, cfg, re] of cases) {
    it(`${label} prints names by default and none when switched off`, () => {
      expect(texts(build(cfg), re).length).toBeGreaterThan(0);
      expect(texts(build({ ...cfg, decorations: { categoryAxis: false } }), re)).toEqual([]);
    });
  }
  it("a cascade keeps its values and shares without the stage names", () => {
    const ns = build({
      kind: "cascade",
      decorations: { categoryAxis: false },
      data: { categories: ["Total", "Won", "Lost"], series: [{ name: "v", values: [100, 60, 20] }] },
    });
    expect(texts(ns, /^stage-label-\d+-1$/).length).toBe(3);
  });
});

describe("seriesLabels:false drops the series names and legends of every kind that prints them", () => {
  it("butterfly: the two flank headers", () => {
    const cfg = { kind: "butterfly", data: { categories: cats, series: two } };
    expect(names(build(cfg), /^header-/)).toEqual(["Women", "Men"]);
    expect(texts(build({ ...cfg, decorations: { seriesLabels: false } }), /^header-/)).toEqual([]);
  });
  it("butterfly: the stacked-flank legend", () => {
    const cfg = {
      kind: "butterfly",
      butterfly: { split: 2 },
      data: {
        categories: cats,
        series: [...two, { name: "A", values: [1, 2, 3, 4] }, { name: "B", values: [2, 2, 2, 2] }],
      },
    };
    expect(texts(build(cfg), /^legend-/).length).toBeGreaterThan(0);
    expect(texts(build({ ...cfg, decorations: { seriesLabels: false } }), /^legend-/)).toEqual([]);
  });
  it("grouped boxplot: the group legend", () => {
    const cfg = {
      kind: "boxplot",
      data: {
        categories: ["North", "South"],
        series: ["2024", "2025"].flatMap((g, i) =>
          ["Min", "Q1", "Median", "Q3", "Max"].map((m, k) => ({ name: `${m} | ${g}`, values: [2 + k + i, 3 + k + i] })),
        ),
      },
    };
    const on = texts(build(cfg), /^legend-/);
    expect(on.length).toBeGreaterThan(0);
    expect(texts(build({ ...cfg, decorations: { seriesLabels: false } }), /^legend-/)).toEqual([]);
  });
  it("tilemap with bar glyphs: the series legend", () => {
    const cfg = {
      kind: "tilemap",
      map: "us",
      tilemap: { glyph: "bars" },
      data: {
        categories: ["CA", "TX", "NY"],
        series: [
          { name: "Sales", values: [5, 6, 7] },
          { name: "Cost", values: [3, 2, 4] },
        ],
      },
    };
    const legendTexts = (ns: any[]) => ns.filter((n) => n.kind === "text" && /Sales|Cost/.test(n.text ?? ""));
    expect(legendTexts(build(cfg)).length).toBeGreaterThan(0);
    expect(legendTexts(build({ ...cfg, decorations: { seriesLabels: false } }))).toEqual([]);
  });
});
