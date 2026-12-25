import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { LineNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import { inkOf } from "./helpers/label-ink";

/**
 * The growth caption flipped below its arrow looking only for clear text, so with a callout taking the places
 * above it came to rest on its own arrow (a Mekko, a 100% stack) or a column further down.
 */
const withCallout = (kind: string, w: number, h: number) => {
  const base = sampleConfig(kind as never) as ChartConfig;
  return {
    ...base,
    width: w,
    height: h,
    decorations: { ...base.decorations, cagr: { from: 0, to: 2 }, callouts: [{ text: "Peak here", category: 1 }] },
  } as ChartConfig;
};
const crosses = (l: LineNode, b: { x0: number; y0: number; x1: number; y1: number }) => {
  for (let i = 0; i <= 400; i++) {
    const t = i / 400;
    const x = l.x1 + (l.x2 - l.x1) * t;
    const y = l.y1 + (l.y2 - l.y1) * t;
    if (x > b.x0 && x < b.x1 && y > b.y0 && y < b.y1) return true;
  }
  return false;
};

describe("the growth caption and its own arrow", () => {
  for (const [kind, w, h] of [
    ["mekko", 480, 300],
    ["stacked100", 320, 200],
    ["stacked", 320, 200],
  ] as const)
    it(`stays off the arrow with a callout: ${kind} ${w}x${h}`, () => {
      const s = buildChart(withCallout(kind, w, h));
      const arrow = s.nodes.find((n) => n.name === "cagr-line") as LineNode;
      const cap = inkOf(s.nodes.find((n) => n.name === "cagr-label") as TextNode);
      expect(crosses(arrow, cap)).toBe(false);
    });
});

describe("the growth caption of a titled Mekko that also has a difference caption", () => {
  for (const [w, h] of [
    [480, 300],
    [320, 200],
  ])
    it(`is not shrunk below the chart font, ${w}x${h}`, () => {
      const base = sampleConfig("mekko") as ChartConfig;
      const cfg = {
        ...base,
        width: w,
        height: h,
        decorations: { ...base.decorations, cagr: { from: 0, to: 2 }, difference: { from: 0, to: 2 } },
      } as ChartConfig;
      const s = buildChart(cfg);
      expect((s.nodes.find((n) => n.name === "cagr-label") as TextNode).fontSize).toBeGreaterThanOrEqual(10);
    });
});
