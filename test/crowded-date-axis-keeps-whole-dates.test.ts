import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { textWidth } from "../src/core/scene";
import { DEFAULT_STYLE } from "../src/core/style";
import type { ChartConfig } from "../src/core/types";

const days = (n: number, step = 1) =>
  Array.from({ length: n }, (_, i) => new Date(Date.UTC(2024, 0, 1 + i * step)).toISOString().slice(0, 10));

function names(kind: ChartConfig["kind"], categories: string[], width: number) {
  const cfg: ChartConfig = {
    kind,
    width,
    height: 260,
    data: { categories, series: [{ name: "Orders", values: categories.map((_, i) => 40 + (i % 7)) }] },
  };
  return buildChart(cfg).nodes.flatMap((n) =>
    n.kind === "text" && n.name?.startsWith("category-") && n.text ? [n] : [],
  );
}

describe("a column or line chart with more dates than its width has room for", () => {
  const dotted = days(25).map((d) => d.split("-").reverse().join("."));
  for (const [what, cats] of [
    ["a month of days", days(31)],
    ["a year of weeks", days(52, 7)],
    ["days written with dots", dotted],
  ] as const)
    for (const kind of ["clustered", "line"] as const)
      for (const width of [320, 480, 550, 700])
        it(`${what}, ${kind}, ${width} wide: some dates, each whole, none on another`, () => {
          const drawn = names(kind, cats, width);
          expect(drawn.length).toBeGreaterThan(2);
          for (const n of drawn) expect(cats).toContain(n.text);
          const spans = drawn.map((n) => {
            const w = textWidth(n.text, n.fontSize ?? 12);
            return [n.x + n.w / 2 - w / 2, n.x + n.w / 2 + w / 2];
          });
          expect(spans[0][0]).toBeGreaterThanOrEqual(-0.01);
          expect(spans[spans.length - 1][1]).toBeLessThanOrEqual(width + 0.01);
          for (let i = 1; i < spans.length; i++) expect(spans[i][0]).toBeGreaterThan(spans[i - 1][1]);
        });

  it("the dates that are named are evenly spaced", () => {
    const at = names("clustered", days(31), 700).map((n) => Number(n.name!.slice("category-".length)));
    expect(new Set(at.slice(1).map((c, i) => c - at[i])).size).toBe(1);
  });

  it("names that are not dates and still tell the columns apart are all kept, shortened", () => {
    const cats = [
      "Denmark",
      "Norway",
      "Sweden",
      "Finland",
      "Germany",
      "Austria",
      "Poland",
      "Spain",
      "Portugal",
      "Italy",
    ];
    const drawn = names("clustered", cats, 220);
    expect(drawn).toHaveLength(10);
    expect(
      drawn.some((n) => n.text.endsWith("…")),
      "the chart is one that has to shorten",
    ).toBe(true);
  });

  /** Fifty years at 480 had no name at all, sixty Danish months none, and forty quarters read "Q1…" forty times. */
  const months = ["jan", "feb", "mar", "apr", "maj", "jun", "jul", "aug", "sep", "okt", "nov", "dec"];
  for (const [what, cats] of [
    ["fifty years", Array.from({ length: 50 }, (_, i) => String(1970 + i))],
    ["sixty Danish months", Array.from({ length: 60 }, (_, i) => `${months[i % 12]} ${2020 + Math.floor(i / 12)}`)],
    ["forty quarters", Array.from({ length: 40 }, (_, i) => `Q${(i % 4) + 1} ${2015 + Math.floor(i / 4)}`)],
    ["twenty quarters", Array.from({ length: 20 }, (_, i) => `Q${(i % 4) + 1} ${22 + Math.floor(i / 4)}`)],
    ["numbered regions", Array.from({ length: 31 }, (_, i) => `Region number ${i + 1}`)],
  ] as const)
    for (const kind of ["clustered", "line"] as const)
      it(`${what}, ${kind}: some names, each whole`, () => {
        const drawn = names(kind, [...cats], 480);
        expect(drawn.length).toBeGreaterThan(2);
        for (const n of drawn) expect(cats).toContain(n.text);
      });

  it("a wider chart does not draw its dates smaller: they are thinned out before they shrink that far", () => {
    const weeks = days(12, 7).map((d) => d.split("-").reverse().join("."));
    for (const width of [480, 560, 640, 960]) {
      const drawn = names("line", weeks, width);
      expect(drawn.length).toBeGreaterThan(2);
      for (const n of drawn)
        expect(n.fontSize, `${n.text} at ${width}`).toBeGreaterThanOrEqual(DEFAULT_STYLE.fontSize * 0.7);
    }
  });
});
