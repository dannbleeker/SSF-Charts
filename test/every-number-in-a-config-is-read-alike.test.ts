import { describe, expect, it } from "vitest";
import { buildChart, normalizeConfig } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

/**
 * "0x10" was 16 in `hundredPercent` and no number in a cell, and a width of "600" was dropped while a gap width of "600" was read:
 * each field had a reader of its own. Every field that takes a number is asked the same texts here.
 */
const base = {
  kind: "line",
  width: 400,
  height: 300,
  data: { categories: ["a", "b", "c", "d"], series: [{ name: "S", values: [1, 2, 3, 4] }] },
};
const FIELDS = [
  "width",
  "height",
  "gapWidth",
  "overlap",
  "scale.min",
  "scale.max",
  "style.fontSize",
  "otherBucket.max",
  "scatter.spreadLimit",
  "scatter.trendDegree",
  "butterfly.split",
  "boxplot.iqrMultiplier",
  "multiples.columns",
  "waterfall.totalIndices.0",
  "waterfall.spacerIndices.0",
  "waterfall.detailGroups.0.of",
  "waterfall.detailGroups.0.indices.0",
  "pie.explode.0",
  "pie.breakout.0",
  "axisBreak.from",
  "axisBreak.to",
  "numberFormat.decimals",
  "labelOffsets.x.dx",
  "labelOffsets.x.dy",
  "data.series.0.values.1",
  "data.hundredPercent.1",
  "data.xExtent.1",
  "decorations.fillOpacity",
  "decorations.forecastFrom",
  "decorations.fillBetween.1",
  "decorations.cagr.from",
  "decorations.cagr.to",
  "decorations.cagr.series",
  "decorations.difference.from",
  "decorations.variance.actual",
  "decorations.variance.reference",
  "decorations.valueLines.0.value",
  "decorations.callouts.0.category",
  "decorations.callouts.0.series",
  "decorations.callouts.0.dx",
  "decorations.bands.0.from",
  "decorations.bands.0.to",
];
/** What stands beside the field, so that the part it is in is one the engine keeps. */
const AROUND: Record<string, unknown> = {
  "waterfall.detailGroups.0": { of: 1, indices: [2] },
  axisBreak: { from: 1, to: 50 },
  "labelOffsets.x": { dx: 1, dy: 1 },
  "decorations.fillBetween": [0, 0],
  "decorations.cagr": { from: 0, to: 9 },
  "decorations.difference": { from: 0, to: 1 },
  "decorations.variance": { actual: 0, reference: 1 },
  "decorations.valueLines.0": { mode: "value", value: 1 },
  "decorations.callouts.0": { text: "t", category: 1 },
  "decorations.bands.0": { axis: "y", from: 0, to: 9 },
};
const isIndex = (k: string) => /^\d+$/.test(k);
function withField(path: string, value: unknown): ChartConfig {
  const cfg = structuredClone(base) as Record<string, unknown>;
  const keys = path.split(".");
  let at = cfg;
  keys.forEach((k, i) => {
    if (i === keys.length - 1) at[k] = value;
    else
      at = (at[k] ??= AROUND[keys.slice(0, i + 1).join(".")]
        ? structuredClone(AROUND[keys.slice(0, i + 1).join(".")])
        : isIndex(keys[i + 1])
          ? []
          : {}) as Record<string, unknown>;
  });
  return cfg as unknown as ChartConfig;
}
const read = (path: string, value: unknown) => {
  let at: unknown = normalizeConfig(withField(path, value));
  for (const k of path.split(".")) at = (at as Record<string, unknown> | undefined)?.[k];
  return at ?? null;
};

describe("a number written as text", () => {
  it.each(FIELDS)("%s", (path) => {
    expect(read(path, 3)).toBe(3);
    for (const text of ["3", " 3 ", "3.0", "0.3e1"]) expect(read(path, text), text).toBe(3);
    if (path === "numberFormat.decimals") return; // a count that is no number prints whole numbers
    const none = read(path, "none");
    for (const text of ["0x3", "0b11", "Infinity", "3,0", ""]) expect(read(path, text), text).toEqual(none);
    expect(none).not.toBe(3);
  });
});

it("a forecast starts at a whole category, dashes and divider alike", () => {
  const drawn = (forecastFrom: unknown) =>
    JSON.stringify(buildChart({ ...base, decorations: { forecastFrom } } as unknown as ChartConfig).nodes);
  expect(drawn(2.4)).toBe(drawn(2));
  expect(drawn("2")).toBe(drawn(2));
  expect(drawn(-1)).toBe(drawn(0));
  expect(drawn("soon")).toBe(drawn(undefined));
});

it("a variance that names no series does not find the Other bucket", () => {
  const labels = (variance: unknown) =>
    buildChart({
      kind: "clustered",
      width: 480,
      height: 300,
      data: {
        categories: ["a", "b"],
        series: [9, 5, 1, 2].map((v, i) => ({ name: `S${i}`, values: [v, v] })),
      },
      otherBucket: { max: 2 },
      decorations: { variance },
    } as unknown as ChartConfig).nodes.filter((n) => /^variance(?!-zero)/.test(n.name ?? "")).length;
  expect(labels({ actual: 0, reference: 1 })).toBeGreaterThan(0);
  for (const none of [null, "x"]) {
    expect(labels({ actual: none, reference: 0 })).toBe(0);
    expect(labels({ actual: 0, reference: none })).toBe(0);
  }
});

it("a categorySort that is neither of the two sorts nothing", () => {
  const order = (categorySort: unknown) =>
    JSON.stringify(
      buildChart({ ...base, kind: "clustered", categorySort } as unknown as ChartConfig).nodes.filter((n) =>
        n.name?.startsWith("category"),
      ),
    );
  expect(order("asc")).toBe(order(undefined));
  expect(order("descending")).not.toBe(order(undefined));
});
