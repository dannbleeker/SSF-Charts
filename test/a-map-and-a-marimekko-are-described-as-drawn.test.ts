import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { tilemapRepeated } from "../src/core/layout/tilemap";
import { tileCategories } from "../src/core/layout/tilemap-layouts";
import type { ChartConfig } from "../src/core/types";

const described = (cfg: object) => buildChart({ width: 480, height: 300, ...cfg } as ChartConfig).desc;
const map = (categories: string[]) => ({
  kind: "tilemap",
  data: { categories, series: [{ name: "Sales", values: categories.map((_, i) => i + 1) }] },
});

/** The description counted regions the map has no tile for, and a region given twice as two. */
it("a tile map is described by the tiles it draws", () => {
  expect(described(map(["CA", "TX", "NY", "FL", "WA", "OR", "NV", "AZ", "UT", "Denmark"]))).toContain("9 categories");
  const twice = map(["CA", "TX", "ca"]);
  expect(described(twice)).toContain("2 categories");
  expect(tilemapRepeated(twice as ChartConfig)).toEqual(["CA"]);
  expect(tilemapRepeated(map(["CA", "TX"]) as ChartConfig)).toEqual([]);
  // A blank last row of a region leaves the tile the value before it.
  const blank = map(["CA", "TX", "CA (new)"]);
  blank.data.categories[2] = "ca";
  (blank.data.series[0].values as (number | null)[])[2] = null;
  expect(tileCategories(blank as ChartConfig)).toEqual([0, 1]);
});

it("a Marimekko is described by the columns it draws", () => {
  const series = [
    { name: "L", values: [1, 0, 3] },
    { name: "R", values: [3, 0, 5] },
  ];
  const data = { categories: ["a", "b", "c"], series };
  expect(described({ kind: "mekko", data })).toContain("2 categories: a, c");
  expect(described({ kind: "mekko", data: { ...data, xExtent: [3, 0, null] } })).toContain("1 category: a");
});

it("a tile of mini bars shows the row the description names, not a blank one after it", () => {
  const cfg = {
    ...map(["TX", "CA", "TX"]),
    map: "us",
    tilemap: { glyph: "bars" },
    data: {
      categories: ["TX", "CA", "TX"],
      series: [
        { name: "Sales", values: [5, 3, null] },
        { name: "Cost", values: [2, 1, null] },
      ],
    },
  };
  const bars = buildChart({ width: 480, height: 300, ...cfg } as ChartConfig).nodes.filter((n) =>
    n.name?.startsWith("glyph-TX"),
  );
  expect(bars).toHaveLength(2);
});

it("a scatter is described by the points it draws, those with an X and a Y", () => {
  const series = [
    { name: "X", values: [1, 2, null] },
    { name: "Y", values: [1, null, 3] },
  ];
  expect(described({ kind: "scatter", data: { categories: ["a", "b", "c"], series } })).toContain("1 point: a");
});

it("a column chart is not described by a row with no number in it", () => {
  const blank = {
    kind: "clustered",
    data: {
      categories: ["Q1", "Q2"],
      series: [
        { name: "A", values: [1, 2] },
        { name: "Empty", values: [null, null] },
      ],
    },
  };
  expect(described(blank)).toContain("1 data series: A.");
});

it("a region given twice shows its mini bars from the last row with a value in any series", () => {
  const cfg = {
    ...map(["CA", "TX", "CA"]),
    tilemap: { glyph: "bars" },
    data: {
      categories: ["CA", "TX", "CA"],
      series: [
        { name: "A", values: [1, 2, null] },
        { name: "B", values: [3, 4, 5] },
      ],
    },
  } as ChartConfig;
  expect(tileCategories(cfg)).toEqual([1, 2]);
  expect(tileCategories({ ...cfg, tilemap: undefined })).toEqual([0, 1]);
});

it.each(["line", "area", "mekko", "waterfall", "combo"] as const)(
  "a %s chart is not described by a row with no number in it either",
  (kind) => {
    const desc = described({
      kind,
      width: 480,
      height: 300,
      data: {
        categories: ["Q1", "Q2", "Q3"],
        series: [
          { name: "North", values: [1, 2, 3] },
          { name: "Empty", values: [null, null, null] },
          { name: "South", values: [4, 5, 6] },
        ],
      },
    });
    expect(desc).toContain("2 data series: North, South.");
  },
);

it("small multiples name the row with no number, whose panel and title they draw", () => {
  const scene = buildChart({
    kind: "clustered",
    width: 480,
    height: 300,
    multiples: { columns: 3 },
    data: {
      categories: ["Q1", "Q2"],
      series: [
        { name: "North", values: [1, 2] },
        { name: "Empty", values: [null, null] },
      ],
    },
  } as unknown as ChartConfig);
  expect(scene.nodes.some((n) => n.kind === "text" && n.text === "Empty")).toBe(true);
  expect(scene.desc).toContain("2 data series: North, Empty.");
});

it("a row with no number is no observation of a violin or a box, and no row of a scatter", () => {
  const rows = [
    [1, 2, 3],
    [2, 3, 4],
    [3, 4, 5],
    [4, 5, 6],
    [5, 6, 7],
    [null, null, null],
  ].map((values, i) => ({
    name: `r${i}`,
    values,
  }));
  const data = { categories: ["A", "B", "C"], series: rows };
  expect(described({ kind: "violin", data })).toContain("5 observations");
  expect(
    described({ kind: "boxplot", data: { ...data, series: [{ name: "r", values: [1, 1, 1] }, ...rows] } }),
  ).toContain("6 observations");
  const xy = ["X", "Y", "Empty"].map((name, i) => ({ name, values: i === 2 ? [null, null] : [1, 2] }));
  for (const kind of ["scatter", "bubble"] as const)
    expect(described({ kind, data: { categories: ["A", "B"], series: xy } })).toContain("2 points: A, B.");
});
