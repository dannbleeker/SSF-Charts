import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { SceneNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/**
 * A callout's bubble is opaque, and the CAGR arrow starts and ends over the
 * columns it names, where a callout on the same column hangs: the bubble covered
 * the arrow's start (or its head) and the arrow seemed to grow out of the comment.
 * `clearCallouts` now treats both ends of the CAGR and the difference arrow as
 * something the bubble must not cover.
 */

const box = (n: { x: number; y: number; w: number; h: number }) => n;
const overlap = (a: ReturnType<typeof box>, b: ReturnType<typeof box>) =>
  Math.min(a.x + a.w, b.x + b.w) - Math.max(a.x, b.x) > 0 && Math.min(a.y + a.h, b.y + b.h) - Math.max(a.y, b.y) > 0;

/** The ends of one arrow, as boxes: its start and the head's full size. */
function ends(nodes: SceneNode[], arrow: "cagr" | "diff"): ReturnType<typeof box>[] {
  const out: ReturnType<typeof box>[] = [];
  for (const n of nodes) {
    if (n.kind === "line" && n.name === `${arrow}-line`) out.push({ x: n.x1 - 3, y: n.y1 - 3, w: 6, h: 6 });
    if (n.kind === "arrowhead" && n.name === `${arrow}-head`)
      out.push({ x: n.x - n.size, y: n.y - n.size, w: 2 * n.size, h: 2 * n.size });
  }
  return out;
}

const chart = (arrow: "cagr" | "difference", category: number, width: number): ChartConfig => {
  const cfg = sampleConfig("stacked");
  cfg.width = width;
  cfg.height = Math.round(width * 0.62);
  cfg.decorations = {
    ...cfg.decorations,
    cagr: undefined,
    difference: undefined,
    [arrow]: { from: 0, to: 3 },
    callouts: [{ text: "Note this one", category }],
  };
  return cfg;
};

describe("a callout bubble stays off the ends of the CAGR and difference arrows", () => {
  it("the reported chart: stacked, CAGR 0 to 3, a callout on category 0 or 3", () => {
    for (const category of [0, 3]) {
      const { nodes } = buildChart(chart("cagr", category, 480));
      const bubble = nodes.find((n) => n.kind === "rect" && n.name === "callout-box-0");
      expect(bubble?.kind).toBe("rect");
      const hit = ends(nodes, "cagr").filter((e) => overlap(box(bubble as never), e));
      expect(hit, `callout on ${category}`).toEqual([]);
    }
  });

  it("holds for the difference arrow and over sizes and categories", () => {
    const bad: string[] = [];
    for (const arrow of ["cagr", "difference"] as const)
      for (const width of [320, 480, 640])
        for (const category of [0, 1, 2, 3]) {
          const { nodes } = buildChart(chart(arrow, category, width));
          const bubble = nodes.find((n) => n.kind === "rect" && n.name === "callout-box-0");
          if (bubble?.kind !== "rect") continue;
          if (ends(nodes, arrow === "cagr" ? "cagr" : "diff").some((e) => overlap(box(bubble), e)))
            bad.push(`${arrow} ${width} on ${category}`);
        }
    expect(bad).toEqual([]);
  });

  it("a bubble the arrow's line crosses steps off it where there is room, and stays beside its column", () => {
    const cfg = chart("cagr", 1, 480);
    const plain = { ...cfg, decorations: { ...cfg.decorations, cagr: undefined } };
    const before = buildChart(plain).nodes.find((n) => n.kind === "rect" && n.name === "callout-box-0");
    const { nodes } = buildChart(cfg);
    const bubble = nodes.find((n) => n.kind === "rect" && n.name === "callout-box-0");
    const line = nodes.find((n) => n.kind === "line" && n.name === "cagr-line");
    if (bubble?.kind !== "rect" || before?.kind !== "rect" || line?.kind !== "line") throw new Error("nodes missing");
    // The line's stretch over the bubble's width lies wholly above or wholly below the bubble.
    const yAt = (x: number) => line.y1 + ((line.y2 - line.y1) * (x - line.x1)) / (line.x2 - line.x1);
    const ys = [yAt(bubble.x), yAt(bubble.x + bubble.w)];
    expect(Math.min(...ys) > bubble.y + bubble.h || Math.max(...ys) < bubble.y).toBe(true);
    expect(Math.abs(bubble.y - before.y)).toBeLessThan(bubble.w + bubble.h);
  });
});
