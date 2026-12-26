import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";

/** A chart's settings travel in the deck, and whoever made the deck wrote them. Every Update draws from them and prints the shapes as text. */
const HUGE = 300_000;
const list = Array.from({ length: 5 * HUGE }, (_, i) => i);
const fields = Object.fromEntries(list.slice(0, HUGE).map((i) => [`k${i}`, 1]));

const cost = (over: object, kind: ChartConfig["kind"] = "stacked"): { ms: number; chars: number } => {
  const cfg = { ...sampleConfig(kind), ...over } as unknown as ChartConfig;
  const started = performance.now();
  const chars = JSON.stringify(buildChart(cfg).nodes).length;
  return { ms: performance.now() - started, chars };
};

describe("a setting that holds a huge list or object where one value belongs", () => {
  const { series, ...rest } = sampleConfig("stacked").data;
  it.each<[string, object, ChartConfig["kind"]?]>([
    ["a text colour", { style: { text: fields } }],
    ["a colour padded with spaces", { style: { text: `#336699${" ".repeat(HUGE)}` } }],
    ["a style of stray fields", { style: { ...fields } }],
    ["the number language", { numberFormat: { locale: list } }],
    ["the forecast's start", { decorations: { forecastFrom: list } }, "line"],
    ["a band's colour", { decorations: { bands: [{ axis: "y", from: 0, to: 9, color: fields }] } }],
    ["a series' pattern", { data: { ...rest, series: series.map((s) => ({ ...s, pattern: fields })) } }],
    [
      "a series' pattern as text",
      { data: { ...rest, series: series.map((s) => ({ ...s, pattern: "A".repeat(HUGE) })) } },
    ],
    ["a band's colour as text", { decorations: { bands: [{ axis: "y", from: 0, to: 9, color: "A".repeat(HUGE) }] } }],
    ["a radar's opacity as text", { decorations: { fillOpacity: "A".repeat(HUGE) } }, "radar"],
    ["stray fields in the decorations", { decorations: fields }, "violin"],
    ["stray fields in a series", { data: { ...rest, series: series.map((s) => ({ ...s, ...fields })) } }],
    ["stray fields beside the kind", { ...fields }],
    ["stray fields in the data", { data: { ...rest, series, ...fields } }],
    ["stray fields in a value line", { decorations: { valueLines: [{ mode: "mean", ...fields }] } }],
  ])("%s is left out", (_name, over, kind) => {
    const { ms, chars } = cost(over, kind);
    expect(chars, "it is written into the shapes").toBeLessThan(60_000);
    expect(ms).toBeLessThan(1000);
  });

  it("reads two bad decorations together as it reads each alone", () => {
    const decorations = { fillBetween: 5, labelContent: "percent" };
    expect(() => buildChart({ ...sampleConfig("line"), decorations } as unknown as ChartConfig)).not.toThrow();
  });

  it("CONTROL: the settings around it still count", () => {
    const scene = buildChart({
      ...sampleConfig("stacked"),
      style: { text: "#123456", axis: fields },
      decorations: { totals: true, valueLines: [{ mode: "value", value: 50 }], forecastFrom: list },
    } as unknown as ChartConfig);
    expect(scene.nodes.some((n) => n.kind === "text" && n.color === "#123456")).toBe(true);
    expect(scene.nodes.some((n) => n.name === "value-line-0")).toBe(true);
  });
});
