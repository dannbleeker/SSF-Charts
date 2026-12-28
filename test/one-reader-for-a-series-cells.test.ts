import { describe, expect, it } from "vitest";
import { buildChart, normalizeConfig, valueExtent } from "../src/core/chart";
import type { ChartConfig, ChartKind } from "../src/core/types";

/** Only a Gantt has date rows. On any other kind a row named "Start" or "Today" was read as dates, and numbers written as text there were blank. */
describe("a series' cells are read by its chart's kind", () => {
  const config = (kind: ChartKind, names: string[], cell: (v: number) => unknown): ChartConfig =>
    ({
      kind,
      width: 480,
      height: 270,
      data: {
        categories: ["Q1", "Q2", "Q3"],
        series: names.map((name, s) => ({ name, values: [10, 20, 30].map((v) => cell(v + s)) })),
      },
    }) as unknown as ChartConfig;
  const kinds: ChartKind[] = ["stacked", "clustered", "line", "area", "waterfall", "radar", "gantt"];
  for (const kind of kinds)
    it(`${kind}: a number written as text in a row named as a date row is that number`, () => {
      for (const names of [
        ["Start", "End"],
        ["Today", "Target"],
        ["Holidays", "Baseline start"],
      ]) {
        const text = buildChart(config(kind, names, String));
        expect(text.nodes).toEqual(buildChart(config(kind, names, (v) => v)).nodes);
      }
    });

  it("a Gantt still reads its dates, and no other kind does", () => {
    const dated = (kind: ChartKind) => normalizeConfig(config(kind, ["Start", "End"], (v) => `2026-01-${v}`)).data;
    expect(dated("gantt").dates).toBe(true);
    expect(dated("gantt").series[0].values[1]).toBe(Date.UTC(2026, 0, 20) / 86_400_000);
    expect(dated("clustered").series[0].values).toEqual([null, null, null]);
  });
});

const plot = (extra: Partial<ChartConfig>): ChartConfig => ({
  kind: "scatter",
  width: 480,
  height: 300,
  data: {
    categories: ["a", "b", "c", "d"],
    series: [
      { name: "X", values: [1, 2, 3, 4] },
      { name: "Y", values: [2, 4, 3, 5] },
    ],
  },
  ...extra,
});

describe("the crossing of the quadrants", () => {
  const at = (x: unknown, y: unknown) =>
    buildChart(plot({ decorations: { quadrants: { x, y } } as unknown as ChartConfig["decorations"] })).nodes;
  it("is read when it is written as text", () => expect(at("10", "3")).toEqual(at(10, 3)));
  it("is no crossing when half of it is no number", () => {
    const none = buildChart(plot({ decorations: {} })).nodes;
    expect(at(null, 3)).toEqual(none);
    expect(at(2, "abc")).toEqual(none);
  });
});

it("a bump chart has no axis that Same scale could set", () => {
  const ranks: ChartConfig = { ...plot({ kind: "line" }), decorations: { bump: true } };
  expect(valueExtent(ranks)).toBeNull();
  expect(valueExtent({ ...ranks, decorations: {} })).not.toBeNull();
  // A slope is drawn before a bump, and has one.
  expect(valueExtent({ ...ranks, decorations: { bump: true, slope: true } })).not.toBeNull();
});
