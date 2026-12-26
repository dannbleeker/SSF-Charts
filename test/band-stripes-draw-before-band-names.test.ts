import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

/**
 * Stripe 0, name 0, stripe 1, name 1: the second stripe was painted over the first name, which was gone from the
 * slide. Every stripe is drawn first and then every name, on the upright and sideways bar and line charts and on
 * the scatter and bubble charts that draw their own bands.
 */
const bands = [
  { axis: "x", from: 1, to: 2, label: "Promotion" },
  { axis: "y", from: 60, to: 100, label: "Above plan" },
] as NonNullable<ChartConfig["decorations"]>["bands"];

const cat = (kind: string, extra: Partial<ChartConfig> = {}) =>
  ({
    kind,
    width: 400,
    height: 260,
    data: {
      categories: ["A", "B", "C", "D"],
      series: [
        { name: "S0", values: [50, 70, 90, 60] },
        { name: "S1", values: [30, 40, 20, 50] },
      ],
    },
    decorations: { bands },
    ...extra,
  }) as ChartConfig;
const xy = (kind: string) =>
  ({
    kind,
    width: 400,
    height: 260,
    data: {
      categories: ["A", "B", "C", "D"],
      series: [
        { name: "x", values: [1, 2, 3, 4] },
        { name: "y", values: [50, 70, 90, 60] },
        ...(kind === "bubble" ? [{ name: "size", values: [5, 8, 3, 6] }] : []),
      ],
    },
    decorations: {
      bands: [
        { axis: "x", from: 1, to: 2, label: "Promotion" },
        { axis: "y", from: 60, to: 100, label: "Above plan" },
      ],
    },
  }) as ChartConfig;

const order = (cfg: ChartConfig) => {
  const names = buildChart(cfg).nodes.map((n) => n.name ?? "");
  const stripes = names.map((n, i) => (/^band-\d+$/.test(n) ? i : -1)).filter((i) => i >= 0);
  const labels = names.map((n, i) => (/^band-label-\d+$/.test(n) ? i : -1)).filter((i) => i >= 0);
  return { stripes, labels };
};

describe("band stripes and band names in draw order", () => {
  const cases: [string, ChartConfig][] = [
    ["clustered", cat("clustered")],
    ["stacked", cat("stacked")],
    ["sideways clustered", cat("clustered", { horizontal: true })],
    ["line", cat("line")],
    ["scatter", xy("scatter")],
    ["bubble", xy("bubble")],
  ];
  for (const [name, cfg] of cases)
    it(`draws every stripe before every name: ${name}`, () => {
      const { stripes, labels } = order(cfg);
      expect(stripes.length).toBe(2);
      expect(labels.length).toBeGreaterThan(0);
      expect(Math.max(...stripes)).toBeLessThan(Math.min(...labels));
    });

  it("a scatter's band lies over the quadrants' tints and under their names and lines", () => {
    const { nodes } = buildChart({
      kind: "scatter",
      data: {
        categories: ["Acme", "Bolt", "Core", "Delta"],
        series: [
          { name: "X", values: [12, 25, 40, 74] },
          { name: "Y", values: [30, 55, 42, 60] },
        ],
      },
      decorations: {
        quadrants: { x: 45, y: 45, labels: ["Niche", "Stars", "Dogs", "Volume"] },
        bands: [{ axis: "x", from: 50, to: 80, label: "Focus" }],
      },
      width: 480,
      height: 300,
    } as ChartConfig);
    const at = (name: string) => nodes.findIndex((n) => n.name === name);
    expect(at("band-0")).toBeGreaterThan(at("quadrant-3"));
    for (const name of ["quadrant-label-1", "quadrant-label-3", "quadrant-x", "quadrant-y"])
      expect(at(name), name).toBeGreaterThan(at("band-0"));
  });
});
