import { describe, expect, it, vi } from "vitest";
import { buildChart, normalizeConfig } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";
import { decimalMark } from "../src/taskpane/cell-number";
import { withSafeStyle } from "../src/taskpane/config-check";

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

  it.each(["decorations", "numberFormat", "labels", "pie", "labelOffsets"] as const)(
    "the pane keeps no stray fields of a deck's chart in %s",
    (part) => {
      const cfg = { ...sampleConfig("stacked"), [part]: { ...fields } } as unknown as ChartConfig;
      expect(Object.keys(withSafeStyle(cfg, true)[part] ?? {}).length).toBeLessThan(HUGE / 10);
      const plain = { ...sampleConfig("stacked"), [part]: { a: 1 } } as unknown as ChartConfig;
      expect(withSafeStyle(plain, true)[part]).toBe(plain[part]);
    },
  );

  it("reads the first ten thousand label nudges and no more", () => {
    const nudges = Object.fromEntries(list.slice(0, HUGE).map((i) => [`x${i}`, { dx: 1, dy: 1 }]));
    const kept = normalizeConfig({ ...sampleConfig("stacked"), labelOffsets: nudges }).labelOffsets ?? {};
    expect(Object.keys(kept)).toHaveLength(10_000);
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

  it("the pane keeps as many value lines as are drawn, and few fields of each", () => {
    const fields = Object.fromEntries(Array.from({ length: 1000 }, (_, i) => ["x" + i, 1]));
    const cfg = {
      kind: "clustered",
      data: { categories: ["a"], series: [{ name: "S", values: [1] }] },
      decorations: {
        valueLines: Array.from({ length: 5000 }, () => ({ mode: "value", value: 1, ...fields })),
        cagr: { from: 0, to: 0, ...fields },
      },
    } as unknown as ChartConfig;
    const { valueLines, cagr } = withSafeStyle(cfg, true).decorations!;
    expect(valueLines).toHaveLength(256);
    expect(Object.keys(valueLines![0]).length).toBeLessThanOrEqual(200);
    expect(Object.keys(cagr!).length).toBeLessThanOrEqual(200);
    const fine = { ...cfg, decorations: { valueLines: [{ mode: "mean" }] } } as ChartConfig;
    expect(withSafeStyle(fine, true)).toBe(fine);
  });

  it("asks for a locale's decimal mark without a new formatter each time", () => {
    decimalMark("da-DK");
    const made = vi.spyOn(Intl, "NumberFormat");
    for (let i = 0; i < 50; i++) expect(decimalMark("da-DK")).toBe(",");
    expect(made).not.toHaveBeenCalled();
    made.mockRestore();
  });
});

it("a language longer than any is not kept, and dates and numbers read as with none", () => {
  const gantt = (locale?: string) =>
    ({
      ...sampleConfig("gantt"),
      numberFormat: { locale, decimals: 1 },
      data: {
        categories: ["Design"],
        series: [
          { name: "Start", values: ["03-01-2026"] },
          { name: "End", values: ["05-01-2026"] },
        ],
      },
    }) as unknown as ChartConfig;
  const long = gantt(`de_${"x".repeat(1_000_000)}`);
  expect(normalizeConfig(long).numberFormat).toEqual({ decimals: 1 });
  expect(normalizeConfig(gantt("da_DK")).numberFormat?.locale).toBe("da_DK");
  // The dates are read in the kept language, so nothing goes over the long one.
  const replace = vi.spyOn(String.prototype, "replace");
  normalizeConfig(long);
  const asked = replace.mock.contexts.some((s) => String(s).length > 1000);
  replace.mockRestore();
  expect(asked).toBe(false);
});
