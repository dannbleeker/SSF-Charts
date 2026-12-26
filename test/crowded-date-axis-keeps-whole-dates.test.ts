import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { textWidth } from "../src/core/scene";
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

  it("names that are not dates are all kept, shortened", () => {
    const cats = Array.from({ length: 31 }, (_, i) => `Region number ${i + 1}`);
    expect(names("clustered", cats, 700)).toHaveLength(31);
  });
});
