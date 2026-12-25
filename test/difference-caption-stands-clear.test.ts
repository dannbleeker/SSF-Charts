import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { RectNode, Scene, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import { inkOf } from "./helpers/label-ink";

/**
 * The difference arrow's caption read to the right of the arrow, where the next column or candle stands: "+31%" was
 * half on the next column, "-2%" on a candle. It takes the first place clear of the data, the text and the arrows,
 * and a caption that is clear already does not move.
 */
const diff = (kind: string, w: number, h: number, from: number, to: number, extra: Partial<ChartConfig> = {}) => {
  const base = sampleConfig(kind as never) as ChartConfig;
  return {
    ...base,
    width: w,
    height: h,
    ...extra,
    decorations: { ...base.decorations, difference: { from, to } },
  } as ChartConfig;
};

/** The paint of the data shapes the caption must not stand on. */
const marks = (s: Scene) =>
  s.nodes.filter(
    (n): n is RectNode =>
      n.kind === "rect" &&
      !!n.fill &&
      n.fill !== "none" &&
      !/^(band|plot|bg|background|legend|callout)/.test(n.name ?? "") &&
      n.w > 2 &&
      n.h > 2,
  );
const caption = (s: Scene) => s.nodes.find((n) => n.name === "diff-label") as TextNode | undefined;

/** The area the caption's ink shares with the data's shapes. */
const onData = (s: Scene) => {
  const c = inkOf(caption(s)!);
  let area = 0;
  for (const m of marks(s)) {
    const w = Math.min(c.x1, m.x + m.w) - Math.max(c.x0, m.x);
    const h = Math.min(c.y1, m.y + m.h) - Math.max(c.y0, m.y);
    if (w > 0.5 && h > 0.5) area += w * h;
  }
  return area;
};

describe("the difference caption", () => {
  const cases: [string, ChartConfig][] = [
    ["stacked 0 to 2", diff("stacked", 400, 260, 0, 2)],
    ["candlestick 0 to 1", diff("candlestick", 480, 300, 0, 1)],
    ["mekko 0 to 1", diff("mekko", 480, 300, 0, 1)],
    ["waterfall 0 to 2", diff("waterfall", 480, 300, 0, 2)],
    ["waterfall 1 to 2", diff("waterfall", 480, 300, 1, 2)],
  ];
  for (const [name, cfg] of cases)
    it(`does not stand on the data: ${name}`, () => {
      const s = buildChart(cfg);
      expect(caption(s)).toBeDefined();
      expect(onData(s)).toBeLessThan(1);
    });

  it("stays inside the canvas", () => {
    for (const [, cfg] of cases) {
      const s = buildChart(cfg);
      const c = inkOf(caption(s)!);
      expect(c.x0).toBeGreaterThanOrEqual(0);
      expect(c.x1).toBeLessThanOrEqual(cfg.width);
      expect(c.y0).toBeGreaterThanOrEqual(0);
    }
  });

  it("does not move when it is clear to the right of its arrow", () => {
    // The last category's arrow has the margin to its right to itself.
    const two = diff("stacked", 400, 260, 0, 1);
    const s = buildChart({
      ...two,
      data: {
        categories: ["A", "B"],
        series: [
          { name: "S0", values: [40, 52] },
          { name: "S1", values: [20, 25] },
        ],
      },
    });
    const arrow = s.nodes.find((n) => n.name === "diff-line") as { x1: number };
    expect(caption(s)!.x).toBeCloseTo(arrow.x1 + 3, 6);
  });

  it("a caption beside a short arrow stays there: its own arrow is no obstacle", () => {
    const scene = buildChart(diff("line", 400, 260, 0, 1));
    const arrow = scene.nodes.find((n) => n.kind === "line" && n.name === "diff-line");
    if (arrow?.kind !== "line") throw new Error("no arrow");
    expect(caption(scene)!.x).toBeCloseTo(arrow.x1 + 3, 5);
  });
});
