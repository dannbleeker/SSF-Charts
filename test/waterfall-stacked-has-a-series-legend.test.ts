import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { textsOf } from "./helpers/label-ink";

/**
 * A stacked waterfall painted its segments in the series colours and named no series anywhere.
 * It has a legend row on top, like the grouped box plot; its total bars are one neutral colour and have no entry.
 */

const categories = ["FY24", "Volume", "Price", "Mix", "Cost", "FY25"];
const products = { name: "Products", values: [1200, 150, 90, -30, -110, 0] };
const services = { name: "Services", values: [640, 80, 40, 15, -60, 0] };
const wf = (series: object[], more: Partial<ChartConfig> = {}): ChartConfig =>
  ({
    kind: "waterfall",
    width: 640,
    height: 360,
    waterfall: { totalIndices: [0, 5] },
    data: { categories, series },
    ...more,
  }) as ChartConfig;

const legendTexts = (cfg: ChartConfig) =>
  textsOf(buildChart(cfg))
    .filter((t) => /^legend-\d+$/.test(t.name ?? ""))
    .map((t) => t.text);

describe("a stacked waterfall's series legend", () => {
  for (const horizontal of [false, true])
    it(`names both series and keys each with its segment colour (${horizontal ? "sideways" : "upright"})`, () => {
      const scene = buildChart(wf([products, services], { horizontal }));
      expect(legendTexts(wf([products, services], { horizontal }))).toEqual(["Products", "Services"]);
      const chips = scene.nodes.filter((n) => n.kind === "rect" && /^legend-chip-/.test(n.name ?? ""));
      const segment = (s: number) => scene.nodes.find((n) => n.kind === "rect" && n.name === `bar-1-s${s}`);
      expect(chips.map((c) => (c.kind === "rect" ? c.fill : ""))).toEqual(
        [0, 1].map((s) => (segment(s)?.kind === "rect" ? (segment(s) as { fill: string }).fill : "?")),
      );
    });

  it("keeps the legend clear of the plot", () => {
    const scene = buildChart(wf([products, services]));
    const legendBottom = Math.max(
      ...scene.nodes
        .filter((n) => /^legend-/.test(n.name ?? "") && "y" in n)
        .map((n) => (n as { y: number; h?: number }).y + 18),
    );
    expect(legendBottom).toBeGreaterThan(0);
    const barTop = Math.min(
      ...scene.nodes.filter((n) => n.kind === "rect" && /^bar-/.test(n.name ?? "")).map((n) => (n as { y: number }).y),
    );
    expect(barTop).toBeGreaterThanOrEqual(legendBottom);
  });

  it("is switched off by Series labels", () => {
    expect(legendTexts(wf([products, services], { decorations: { seriesLabels: false } }))).toEqual([]);
  });

  it("is not drawn for one series, nor for a series plus a Target, which draw as they did", () => {
    const target = { name: "Target", values: [null, null, null, null, null, 2000] };
    for (const series of [[products], [products, target]]) {
      expect(legendTexts(wf(series))).toEqual([]);
      for (const horizontal of [false, true])
        expect(JSON.stringify(buildChart(wf(series, { horizontal })))).toBe(
          JSON.stringify(buildChart(wf(series, { horizontal, decorations: { seriesLabels: false } }))),
        );
    }
  });
});
