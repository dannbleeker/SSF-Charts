import { describe, expect, it } from "vitest";

import { buildChart, describeChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

/**
 * A pinned end the data cannot live in was judged after the ticks were rounded, so a minimum of 45 over a highest bar of 40 drew an
 * empty chart, and what is drawn on top (targets, whiskers, value lines, an arrow) was placed as if the pin were in use.
 */
const categories = ["a", "b", "c"];
const rows = (...series: [string, number[]][]) => ({
  categories,
  series: series.map(([name, values]) => ({ name, values })),
});
const S: [string, number[]] = ["S", [10, 25, 40]];
const base = { width: 400, height: 260 };
const line = (value: number) => ({ valueLines: [{ mode: "value" as const, value }] });
const arrow = { decorations: { cagr: { from: 0, to: 2 } }, valueAxisTitle: "mio. kr." };
const CASES: [string, Partial<ChartConfig>, number][] = [
  ["columns", { kind: "clustered", data: rows(S) }, 40],
  ["bars", { kind: "clustered", horizontal: true, data: rows(S) }, 40],
  ["stacked", { kind: "stacked", data: rows(S, ["T", [5, 5, 5]]) }, 45],
  ["line", { kind: "line", data: rows(S) }, 40],
  ["area", { kind: "area", data: rows(S) }, 40],
  ["waterfall", { kind: "waterfall", data: rows(S) }, 75],
  ["combo", { kind: "combo", data: rows(S, ["L", [5, 6, 7]]) }, 40],
  ["radar", { kind: "radar", data: rows(S) }, 40],
  ["targets", { kind: "clustered", data: rows(S, ["Target", [80, 90, 100]]) }, 100],
  ["error bars", { kind: "clustered", data: rows(S, ["Error", [5, 5, 15]]) }, 55],
  ["a value line", { kind: "clustered", data: rows(S), decorations: line(100) }, 100],
  ["a growth arrow", { kind: "clustered", data: rows(S), ...arrow }, 40],
  ["a growth arrow on a line", { kind: "line", data: rows(S), ...arrow }, 40],
  ["a logarithmic axis", { kind: "clustered", logScale: true, data: rows(S) }, 40],
  ["small multiples", { kind: "clustered", data: rows(S, ["T", [5, 5, 5]]), multiples: { columns: 2 } }, 40],
  [
    "candlestick",
    {
      kind: "candlestick",
      data: rows(["Open", [10, 20, 30]], ["High", [20, 30, 40]], ["Low", [5, 15, 25]], ["Close", [15, 25, 35]]),
    },
    40,
  ],
];

/** Kinds whose axis follows their data: each was judged by a range with zero in it, or by none, so a value line stood where the pin would have put it. */
const AWAY = [120, 150, 180];
const FOLLOWS: [string, Partial<ChartConfig>][] = [
  [
    "candlestick",
    {
      kind: "candlestick",
      data: rows(["Open", AWAY], ["High", [130, 160, 190]], ["Low", [110, 140, 170]], ["Close", AWAY]),
    },
  ],
  ["violin", { kind: "violin", data: rows(["1", AWAY], ["2", [130, 155, 190]], ["3", [125, 140, 185]]) }],
  ["boxplot", { kind: "boxplot", data: rows(["1", AWAY], ["2", [130, 155, 190]], ["3", [125, 140, 185]]) }],
  ["sparkline", { kind: "line", data: rows(["S", AWAY]), decorations: { sparkline: true } }],
  [
    "slope",
    {
      kind: "line",
      data: { categories: ["a", "b"], series: [{ name: "S", values: [120, 180] }] },
      decorations: { slope: true },
    },
  ],
];
describe.each(FOLLOWS)("%s", (_, over) => {
  const at = (value: number, scale?: ChartConfig["scale"], cagr?: { from: number; to: number }) =>
    buildChart({ ...base, ...over, scale, decorations: { ...over.decorations, ...line(value), cagr } } as ChartConfig)
      .nodes;
  it.each([50, 250, 500])("a value line at %i is drawn as without the pin", (value) => {
    for (const scale of [{ max: 100 }, { min: 200 }, { min: 1000 }]) {
      expect(at(value, scale)).toEqual(at(value));
      expect(at(value, scale, { from: 0, to: 1 })).toEqual(at(value, undefined, { from: 0, to: 1 }));
    }
  });
  it("the axis reaches a value line at zero", () => {
    const y = (value: number) => {
      const n = at(value).find((node) => node.name?.startsWith("value-line") && node.kind === "line");
      return n?.kind === "line" ? n.y1 : NaN;
    };
    const top = (value: number) =>
      Math.min(...at(value).flatMap((n) => (n.kind === "line" && !n.name?.startsWith("value-line") ? [n.y1] : [])));
    expect(at(0)).not.toEqual(at(150));
    // Zero and a hair over zero stand on one height.
    expect(y(0)).toBeCloseTo(y(0.001), 0);
    expect(top(0)).toBeCloseTo(top(0.001), 0);
  });
});

it("a minimum between the data and a value line leaves no small multiple empty", () => {
  const cfg = {
    ...base,
    kind: "clustered",
    data: rows(S, ["T", [5, 5, 5]]),
    multiples: { columns: 2 },
    decorations: line(500),
  } as ChartConfig;
  expect(buildChart({ ...cfg, scale: { min: 200 } }).nodes).toEqual(buildChart(cfg).nodes);
});

it("a Pareto keeps its own axis too", () => {
  const cfg: ChartConfig = {
    kind: "combo",
    pareto: true,
    width: 480,
    height: 300,
    data: { categories: ["a", "b", "c"], series: [{ name: "S", values: [50, 30, 20] }] },
  };
  expect(buildChart({ ...cfg, scale: { min: 1000 } }).nodes).toEqual(buildChart(cfg).nodes);
});

describe("a pinned end just past the data", () => {
  for (const [name, over, top] of CASES) {
    const cfg = { ...base, ...over } as ChartConfig;
    it(`${name}: drawn as without it`, () => {
      const own = buildChart(cfg).nodes;
      for (let by = 0; by <= 60; by += 1) expect(buildChart({ ...cfg, scale: { min: top + by } }).nodes).toEqual(own);
      for (const max of [0, -5, -80]) expect(buildChart({ ...cfg, scale: { max } }).nodes).toEqual(own);
      expect(buildChart({ ...cfg, scale: { min: 20, max: 20 } }).nodes).toEqual(own);
    });
    it(`${name}: a minimum inside the data is used`, () => {
      expect(buildChart({ ...cfg, scale: { min: 12 } }).nodes).not.toEqual(buildChart(cfg).nodes);
    });
  }

  it("two ends the author set are taken as they are", () => {
    const cfg = { ...base, kind: "clustered", data: rows(S) } as ChartConfig;
    expect(buildChart({ ...cfg, scale: { min: 50, max: 90 } }).nodes).not.toEqual(buildChart(cfg).nodes);
  });

  it("a day listed twice is one day in a calendar's description", () => {
    const data = { categories: ["2026-01-05", "2026-01-06", "2026-01-06"], series: [{ name: "S", values: [1, 2, 3] }] };
    const cfg = { ...base, kind: "heatmap", heatmap: { calendar: true }, data } as ChartConfig;
    expect(describeChart(cfg)).toContain("2 categories: 2026-01-05, 2026-01-06");
  });
});
