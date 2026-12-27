import { describe, expect, it } from "vitest";
import { buildChart, valueExtent } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

const texts = (cfg: unknown, name: RegExp) =>
  buildChart(cfg as ChartConfig).nodes.flatMap((n) => (n.kind === "text" && name.test(n.name ?? "") ? [n.text] : []));
const size = { width: 640, height: 360 };

it("Same scale reads a clustered-stacked chart as its axis does: to the tallest stack, not to their sum", () => {
  const series = [
    { name: "x1", values: [60, 50], stack: 0 },
    { name: "x2", values: [40, 50], stack: 0 },
    { name: "y1", values: [70, 60], stack: 1 },
    { name: "y2", values: [-30, 40], stack: 1 },
  ];
  const cfg = { kind: "stacked", ...size, data: { categories: ["A", "B"], series } } as unknown as ChartConfig;
  expect(valueExtent(cfg)).toEqual({ min: -30, max: 100 });
  for (const s of series) s.stack = 0;
  expect(valueExtent(cfg)).toEqual({ min: -30, max: 200 });
});

it("a cascade's stage and remainder never read 100% and 0% beside each other", () => {
  const cfg = {
    kind: "cascade",
    ...size,
    decorations: { segmentLabels: true, categoryAxis: true },
    data: { categories: ["Calls", "Answered", "Solved"], series: [{ name: "S", values: [20000, 19999, 19990] }] },
  };
  const drawn = texts(cfg, /^(stage|drop)-label/).join(" ");
  expect(drawn).toContain("99.995%");
  expect(drawn).toContain("(0.01%)");
  expect(drawn).not.toMatch(/\b100\.0%|\(0\.0%/);
});

it("a Pareto's running share reads 100% at the last column only", () => {
  const pareto = (values: number[], extra = {}) => ({
    kind: "clustered",
    pareto: true,
    ...size,
    ...extra,
    decorations: { segmentLabels: true },
    data: { categories: values.map((_, i) => `C${i}`), series: [{ name: "S", values }] },
  });
  expect(texts(pareto([996, 3, 1]), /^combo-label-/)).toEqual(["99.6%", "99.9%", "100%"]);
  expect(texts(pareto([50, 30, 20]), /^combo-label-/), "CONTROL").toEqual(["50%", "80%", "100%"]);
});

it("a variance of 99.7 is a number, not a share", () => {
  const cfg = {
    kind: "clustered",
    ...size,
    decorations: { variance: { actual: 0, reference: 1 } },
    data: {
      categories: ["A", "B", "C"],
      series: [
        { name: "Actual", values: [1299.7, 1320, 1245] },
        { name: "Plan", values: [1200, 1200, 1200] },
      ],
    },
  };
  expect(texts(cfg, /^variance-label/)).toEqual(["+100", "+120", "+45"]);
});

it("a total of a stacked waterfall is not labelled with one series' name", () => {
  const cfg = {
    kind: "waterfall",
    ...size,
    waterfall: { totalIndices: [3] },
    decorations: { segmentLabels: true, labelContent: ["series", "value"] },
    data: {
      categories: ["Start", "Up", "Down", "End"],
      series: [
        { name: "Price", values: [100, 20, -5, null] },
        { name: "Volume", values: [50, 5, -10, null] },
      ],
    },
  };
  expect(texts(cfg, /^label-3/)).toEqual(["160"]);
  cfg.data.series.pop();
  expect(texts(cfg, /^label-3/), "CONTROL: one series is the total's own").toEqual(["Price 115"]);
});

describe("a percent on a clustered-stacked chart", () => {
  it.each([false, true])("is the share of the stack the segment stands in (sideways: %s)", (horizontal) => {
    const scene = buildChart({
      kind: "stacked",
      width: 640,
      height: 360,
      horizontal,
      data: {
        categories: ["Q1"],
        series: [
          { name: "a1", values: [30], stack: 0 },
          { name: "a2", values: [10], stack: 0 },
          { name: "b1", values: [40], stack: 1 },
          { name: "b2", values: [60], stack: 1 },
        ],
      },
      decorations: { segmentLabels: true, labelContent: ["percent"] },
    });
    const said = [0, 1, 2, 3].map((s) => scene.nodes.find((n) => n.name === `label-${s}-0`));
    expect(said.map((n) => n?.kind === "text" && n.text)).toEqual(["75%", "25%", "40%", "60%"]);
  });
});
