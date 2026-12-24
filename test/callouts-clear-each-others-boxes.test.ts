import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { RectNode } from "../src/core/scene";
import { sampleConfig } from "../src/core/samples";

/**
 * Two callouts were cleared against each other's SENTENCE and not each other's box, which is opaque and `fs * 1.2` wider
 * than its text: neighbouring boxes overlapped by 2 to 3 pt (a treemap's "Peak season" and "+8% vs PY", 640x400).
 */
const overlap = (a: RectNode, b: RectNode) =>
  Math.max(0, Math.min(a.x + a.w, b.x + b.w) - Math.max(a.x, b.x)) *
  Math.max(0, Math.min(a.y + a.h, b.y + b.h) - Math.max(a.y, b.y));

const boxes = (cfg: any) =>
  buildChart(cfg).nodes.filter((n): n is RectNode => n.kind === "rect" && /^callout-box-\d+$/.test(n.name ?? ""));

describe("two callouts do not overlap each other's boxes", () => {
  it("the reported treemap, 640x400", () => {
    const cfg: any = { ...sampleConfig("treemap"), width: 640, height: 400 };
    cfg.decorations = {
      ...cfg.decorations,
      callouts: [
        { text: "Peak season", category: 0 },
        { text: "+8% vs PY", category: 1 },
      ],
    };
    const [a, b] = boxes(cfg);
    expect(b).toBeTruthy();
    expect(overlap(a, b)).toBe(0);
  });

  it("holds for neighbouring anchors on the kinds that crowd their bubbles", () => {
    const bad: string[] = [];
    let seen = 0;
    for (const kind of ["treemap", "mekko", "sunburst", "stacked100"] as const)
      for (const [width, height] of [
        [480, 300],
        [640, 400],
        [960, 540],
      ])
        for (const category of [0, 1, 2]) {
          const cfg: any = { ...sampleConfig(kind), width, height };
          const callouts = [
            { text: "Peak season", category },
            { text: "+8% vs PY", category: category + 1 },
          ];
          const [a, b] = boxes({ ...cfg, decorations: { ...cfg.decorations, callouts } });
          if (!a || !b) continue;
          seen++;
          if (overlap(a, b) > 0) bad.push(`${kind} ${width}x${height} ${category}: ${overlap(a, b).toFixed(1)}`);
        }
    expect(seen).toBeGreaterThan(20);
    expect(bad).toEqual([]);
  });
});
