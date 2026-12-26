import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { RectNode, Scene, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import { inkOf } from "./helpers/label-ink";

/**
 * A step that crosses zero (the cash bridge's "-280", from +150 down to -130) has the grey zero line through the
 * middle of its bar, and its number was centred there: the line struck it. The number moves into the larger side of
 * the bar where it fits and stays put where neither side has the room.
 */
const bridge = (
  w: number,
  h: number,
  fs: number,
  horizontal: boolean,
  extra: Partial<ChartConfig> = {},
): ChartConfig => ({
  kind: "waterfall",
  horizontal,
  width: w,
  height: h,
  style: { fontSize: fs },
  title: "Cash bridge",
  valueAxisTitle: "EURk",
  data: {
    categories: ["Opening", "Receipts", "Payroll", "Suppliers", "Capex", "Tax", "Closing"],
    series: [{ name: "Cash", values: [120, 340, -310, -280, -90, -45, 0] }],
  },
  waterfall: { totalIndices: [0, 6] },
  decorations: { segmentLabels: true, valueAxis: true, categoryAxis: true },
  ...extra,
});

const label = (s: Scene, text: string) => s.nodes.find((n): n is TextNode => n.kind === "text" && n.text === text)!;
const baseline = (s: Scene) => s.nodes.find((n) => n.kind === "line" && n.name === "baseline")!;
const bar = (s: Scene, name: string) => s.nodes.find((n): n is RectNode => n.kind === "rect" && n.name === name)!;

/** Does the zero line pass through the number's ink? */
const struck = (s: Scene, text: string) => {
  const ink = inkOf(label(s, text));
  const z = baseline(s);
  if (z.kind !== "line") throw new Error("no baseline");
  return z.y1 === z.y2 ? z.y1 > ink.y0 && z.y1 < ink.y1 : z.x1 > ink.x0 && z.x1 < ink.x1;
};

describe("a number inside a bar that crosses zero stands off the zero line", () => {
  for (const horizontal of [false, true])
    for (const [w, h, fs] of [
      [640, 360, 14],
      [480, 300, 12],
      [320, 200, 10],
      [960, 540, 18],
    ] as const)
      it(`${horizontal ? "sideways" : "upright"} ${w}x${h} at ${fs}: "-280" is off the line and inside its bar`, () => {
        const s = buildChart(bridge(w, h, fs, horizontal));
        expect(struck(s, "-280")).toBe(false);
        const ink = inkOf(label(s, "-280"));
        const r = bar(s, "bar-3");
        if (horizontal) {
          expect(ink.x0).toBeGreaterThanOrEqual(r.x);
          expect(ink.x1).toBeLessThanOrEqual(r.x + r.w);
        } else {
          expect(ink.y0).toBeGreaterThanOrEqual(r.y);
          expect(ink.y1).toBeLessThanOrEqual(r.y + r.h);
        }
      });

  it("the steps that do not cross zero keep their place, centred in the bar", () => {
    const s = buildChart(bridge(640, 360, 14, false));
    for (const [text, name] of [
      ["+340", "bar-1"],
      ["-310", "bar-2"],
      ["-90", "bar-4"],
    ] as const) {
      const ink = inkOf(label(s, text));
      const r = bar(s, name);
      expect(Math.abs((ink.y0 + ink.y1) / 2 - (r.y + r.h / 2))).toBeLessThan(1.5);
    }
  });

  for (const horizontal of [false, true])
    it(`${horizontal ? "sideways" : "upright"}: a bar with no room on either side of zero keeps its number in the middle`, () => {
      // 12 down to -12 beside a 200 climb: the bar holds its number, but neither half of it does.
      const cfg = bridge(320, 200, 10, horizontal);
      cfg.data.series[0].values = [12, -24, 200, 0, 0, 0, 0];
      const s = buildChart(cfg);
      const t = s.nodes.find((n): n is TextNode => n.name === "label-1")!;
      const r = bar(s, "bar-1");
      if (horizontal) expect(t.x + t.w / 2).toBeCloseTo(r.x + r.w / 2, 5);
      else expect(t.y + t.h / 2).toBeCloseTo(r.y + r.h / 2, 5);
    });
});
