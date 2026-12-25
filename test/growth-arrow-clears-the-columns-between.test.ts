import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { LineNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import { inkOf } from "./helpers/label-ink";

/**
 * The growth arrow is a straight line between two column tops, lifted over their labels: a waterfall's middle
 * columns stand higher than either end, so it ran through "+14" and over a bar. It lifts past them too while the
 * caption still fits under the title.
 */
const waterfall = (w: number, h: number, extra: Partial<ChartConfig> = {}) => {
  const base = sampleConfig("waterfall") as ChartConfig;
  return {
    ...base,
    width: w,
    height: h,
    ...extra,
    decorations: { ...base.decorations, cagr: { from: 0, to: 5 } },
  } as ChartConfig;
};
const through = (l: LineNode, b: { x0: number; y0: number; x1: number; y1: number }) => {
  for (let i = 0; i <= 400; i++) {
    const t = i / 400;
    const x = l.x1 + (l.x2 - l.x1) * t;
    const y = l.y1 + (l.y2 - l.y1) * t;
    if (x > b.x0 && x < b.x1 && y > b.y0 && y < b.y1) return true;
  }
  return false;
};

describe("the growth arrow over a waterfall", () => {
  for (const [name, cfg] of [
    ["320x200 with a footnote", waterfall(320, 200, { footnote: "Source: company reports, 2025 (unaudited figures)" })],
    ["320x200", waterfall(320, 200)],
    ["480x300", waterfall(480, 300)],
  ] as const)
    it(`is clear of every label it passes: ${name}`, () => {
      const s = buildChart(cfg);
      const arrow = s.nodes.find((n) => n.name === "cagr-line") as LineNode;
      const hit = s.nodes
        .filter((n): n is TextNode => n.kind === "text" && /^label-\d+/.test(n.name ?? ""))
        .filter((t) => through(arrow, inkOf(t)))
        .map((t) => t.text);
      expect(hit).toEqual([]);
    });
});
