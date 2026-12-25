import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { Scene, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import { sharedInk, textsOf } from "./helpers/label-ink";

/**
 * Where no arrow is drawn (a Mekko) the caption stands over its column's total. An untitled chart had no row
 * above the totals, so it stood ON the total; now the row is reserved, and a caption that still finds no clear
 * place is left out rather than drawn on another text.
 */
const mekko = (w: number, h: number, titled: boolean, extra: Partial<ChartConfig> = {}) => {
  const base = sampleConfig("mekko") as ChartConfig;
  const c = {
    ...base,
    width: w,
    height: h,
    ...extra,
    decorations: { ...base.decorations, difference: { from: 0, to: 1 } },
  };
  if (!titled) delete (c as { title?: string }).title;
  return c as ChartConfig;
};
const onText = (s: Scene) => {
  const cap = s.nodes.find((n) => n.name === "diff-label") as TextNode | undefined;
  return cap
    ? textsOf(s)
        .filter((t) => t !== cap && sharedInk(cap, t) > 1)
        .map((t) => t.name)
    : [];
};

describe("a caption with no arrow", () => {
  for (const [w, h] of [
    [320, 200],
    [480, 300],
    [240, 160],
  ])
    it(`is drawn on no other text, untitled ${w}x${h}`, () => {
      const s = buildChart(mekko(w, h, false));
      expect(s.nodes.some((n) => n.name === "diff-label")).toBe(true);
      expect(onText(s)).toEqual([]);
    });
  for (const [w, h] of [
    [320, 200],
    [240, 160],
  ])
    it(`is on no other text, or left out, titled ${w}x${h}`, () => {
      expect(onText(buildChart(mekko(w, h, true)))).toEqual([]);
    });
  it("finds its place over one of twenty narrow columns", () => {
    const base = mekko(480, 300, false);
    const n = 20;
    const cfg = {
      ...base,
      data: {
        categories: Array.from({ length: n }, (_, i) => `R${i}`),
        series: base.data.series.map((s) => ({
          ...s,
          values: Array.from({ length: n }, (_, i) => 10 + ((i * 7) % 13)),
        })),
      },
      decorations: { ...base.decorations, difference: { from: 3, to: 4 } },
    } as ChartConfig;
    const s = buildChart(cfg);
    expect(s.nodes.some((x) => x.name === "diff-label")).toBe(true);
    expect(onText(s)).toEqual([]);
  });
});

describe("a caption with no arrow that stands clear of every text", () => {
  for (const [w, h, from, to] of [
    [240, 160, 0, 2],
    [320, 200, 0, 1],
    [320, 200, 1, 0],
  ])
    it(`is kept, titled ${w}x${h} ${from}->${to}`, () => {
      const base = mekko(w, h, true);
      const cfg = { ...base, decorations: { ...base.decorations, difference: { from, to } } } as ChartConfig;
      const s = buildChart(cfg);
      expect(s.nodes.some((n) => n.name === "diff-label")).toBe(true);
      expect(onText(s)).toEqual([]);
    });
});
