import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { LineNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import { inkOf, sharedInk, textsOf } from "./helpers/label-ink";

/**
 * The "+x% p.a." caption of a plain line chart stood on two numbers where the arrow had clear air a little to one
 * side: its only moves were up and down, and the numbers of close lines had taken the spot above. Before it stands
 * on a number it looks along its arrow, above it and then below, for a place of its own.
 */
const config = {
  kind: "line",
  width: 360,
  height: 450,
  data: {
    categories: ["C1", "C2", "C3", "C4", "C5", "C6"],
    series: [
      { name: "S0", values: [152, 148, 166, 152, 135, 137] },
      { name: "S1", values: [167, 155, 167, 164, 135, 133] },
      { name: "S2", values: [164, 138, 177, 169, 166, 145] },
      { name: "S3", values: [168, 138, 158, 175, 139, 170] },
    ],
  },
  decorations: { labels: true, cagr: { from: 0, to: 5 }, valueLines: [{ mode: "mean" }] },
} as ChartConfig;

describe("the growth caption looks along its arrow before it stands on a number", () => {
  it("shares no ink with any number, and the arrow does not run through it", () => {
    const scene = buildChart(config);
    const caption = scene.nodes.find((n) => n.name === "cagr-label") as TextNode;
    const arrow = scene.nodes.find((n) => n.name === "cagr-line") as LineNode;
    for (const t of textsOf(scene))
      if (t !== caption) expect(sharedInk(caption, t), `${t.name} ${t.text}`).toBeLessThanOrEqual(1);
    const ink = inkOf(caption);
    for (let k = 0; k <= 200; k++) {
      const x = arrow.x1 + ((arrow.x2 - arrow.x1) * k) / 200;
      const y = arrow.y1 + ((arrow.y2 - arrow.y1) * k) / 200;
      expect(x > ink.x0 && x < ink.x1 && y > ink.y0 && y < ink.y1, `arrow at ${k}/200`).toBe(false);
    }
  });

  it("stays beside its arrow, within the arrow's run and a few lines of it", () => {
    const scene = buildChart(config);
    const caption = scene.nodes.find((n) => n.name === "cagr-label") as TextNode;
    const arrow = scene.nodes.find((n) => n.name === "cagr-line") as LineNode;
    const ink = inkOf(caption);
    expect(ink.x0).toBeGreaterThanOrEqual(Math.min(arrow.x1, arrow.x2) - 0.5);
    expect(ink.x1).toBeLessThanOrEqual(Math.max(arrow.x1, arrow.x2) + 0.5);
    const cx = (ink.x0 + ink.x1) / 2;
    const yAt = arrow.y1 + ((arrow.y2 - arrow.y1) * (cx - arrow.x1)) / (arrow.x2 - arrow.x1);
    expect(Math.abs((ink.y0 + ink.y1) / 2 - yAt)).toBeLessThan(3 * caption.fontSize);
  });
});
