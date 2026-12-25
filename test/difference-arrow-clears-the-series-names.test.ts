import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { LineNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import { inkOf } from "./helpers/label-ink";

/**
 * On a line or area chart the plot ends at its last category and the difference arrow stands 10 pt past it, in the
 * strip the series names also took: the arrow was drawn through "Brand A". With the arrow at the last category the
 * strip holds the arrow, its caption and then the names. An arrow at an earlier category, or none, leaves the chart
 * exactly as it was. And with no arrow drawn (a Mekko) the caption is the later column's, not the next one's.
 */
const diff = (kind: string, w: number, h: number, from: number, to: number) => {
  const base = sampleConfig(kind as never) as ChartConfig;
  return {
    ...base,
    width: w,
    height: h,
    decorations: { ...base.decorations, difference: { from, to } },
  } as ChartConfig;
};
const names = (cfg: ChartConfig) =>
  buildChart(cfg).nodes.filter((n): n is TextNode => n.kind === "text" && /^series-label-\d+$/.test(n.name ?? ""));

describe("the difference arrow and the series names", () => {
  const cases: [string, number, number, number, number][] = [
    ["line", 480, 300, 3, 4],
    ["line", 320, 200, 4, 0],
    ["line", 900, 500, 0, 4],
    ["area", 480, 300, 0, 4],
    ["area", 480, 300, 4, 0],
    ["area", 320, 200, 4, 3],
  ];
  for (const [kind, w, h, f, t] of cases)
    it(`keeps the names right of the arrow and its caption: ${kind} ${w}x${h} ${f} to ${t}`, () => {
      const cfg = diff(kind, w, h, f, t);
      const s = buildChart(cfg);
      const arrow = s.nodes.find((n) => n.name === "diff-line") as LineNode;
      const cap = inkOf(s.nodes.find((n) => n.name === "diff-label") as TextNode);
      expect(names(cfg).length).toBeGreaterThan(0);
      for (const n of names(cfg)) {
        const ink = inkOf(n);
        expect(ink.x0, n.text).toBeGreaterThan(arrow.x1 + 2);
        expect(ink.x0, n.text).toBeGreaterThanOrEqual(cap.x1 - 0.5);
      }
    });

  it("does not move a chart whose arrow stands at an earlier category", () => {
    const cfg = diff("line", 480, 300, 1, 2);
    const without = { ...cfg, decorations: { ...cfg.decorations, difference: undefined } } as ChartConfig;
    expect(names(cfg).map((n) => n.x)).toEqual(names(without).map((n) => n.x));
  });

  it("puts a Mekko's caption over the later column, not the next one", () => {
    const cfg = diff("mekko", 480, 300, 0, 1);
    const s = buildChart(cfg);
    const cap = inkOf(s.nodes.find((n) => n.name === "diff-label") as TextNode);
    const total = (i: number) => s.nodes.find((n) => n.name === `total-${i}`) as TextNode;
    const mid = (cap.x0 + cap.x1) / 2;
    expect(mid).toBeGreaterThan(total(1).x);
    expect(mid).toBeLessThan(total(1).x + total(1).w);
  });
});
