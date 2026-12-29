import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { wedgeFanSteps } from "../src/core/geometry";
import { sampleConfig } from "../src/core/samples";
import type { WedgeNode } from "../src/core/scene";
import { wedgeFanFrame } from "../src/render/fan-geometry";

/** PowerPoint draws a slice with a hole as rectangles. None may stand in the slice beside it, at either rim. */
const corners = (f: ReturnType<typeof wedgeFanFrame>) => {
  const [cx, cy] = [f.left + f.width / 2, f.top + f.height / 2];
  const t = (f.mid * Math.PI) / 180;
  return [-1, 1].flatMap((a) =>
    [-1, 1].map((b) => {
      const [x, y] = [(a * f.width) / 2, (b * f.height) / 2];
      return { x: cx + x * Math.cos(t) - y * Math.sin(t), y: cy + x * Math.sin(t) + y * Math.cos(t) };
    }),
  );
};

/** How far the point stands outside the two edges of a slice from `start` to `end` degrees, in points. */
const outside = (p: { x: number; y: number }, start: number, end: number) => {
  const past = (deg: number, side: number) => {
    const t = (deg * Math.PI) / 180;
    // Only beside the edge itself, not behind the centre.
    return p.x * Math.sin(t) - p.y * Math.cos(t) > 0 ? side * (p.x * Math.cos(t) + p.y * Math.sin(t)) : 0;
  };
  return Math.max(past(start, -1), past(end, 1));
};

describe("a ring slice drawn as a fan", () => {
  it.each([
    [150, 82, 30],
    [150, 82, 110],
    [110, 70, 24],
    [200, 160, 90],
    [120, 30, 45],
  ])("of radius %s, hole %s and %s degrees stays inside its angles", (r, innerR, span) => {
    const wedge = { cx: 0, cy: 0, r, innerR, startAngle: -90, endAngle: -90 + span };
    const { steps } = wedgeFanSteps(r, span, innerR);
    expect(steps).toBeGreaterThan(1);
    for (let i = 0; i < steps; i++) {
      const frame = wedgeFanFrame(wedge, i);
      // The end pieces are the ones that show: a middle one may lap over its own slice only.
      for (const p of corners(frame))
        expect(outside(p, wedge.startAngle, wedge.endAngle), `piece ${i}`).toBeLessThan(1);
    }
  });

  /** The share of the slice no rectangle covers, and how far the farthest corner stands past its edges. */
  const fit = (w: WedgeNode) => {
    const span = w.endAngle - w.startAngle;
    const frames = Array.from({ length: wedgeFanSteps(w.r, span, w.innerR).steps }, (_, i) => wedgeFanFrame(w, i));
    const covered = (x: number, y: number) =>
      frames.some((f) => {
        const [dx, dy] = [x - f.left - f.width / 2, y - f.top - f.height / 2];
        const t = (-f.mid * Math.PI) / 180;
        const [u, v] = [dx * Math.cos(t) - dy * Math.sin(t), dx * Math.sin(t) + dy * Math.cos(t)];
        return Math.abs(u) <= f.width / 2 && Math.abs(v) <= f.height / 2;
      });
    let bare = 0;
    for (let a = 0.5; a < 40; a++)
      for (let b = 0.5; b < 40; b++) {
        const t = ((w.startAngle + (span * a) / 40) * Math.PI) / 180;
        const r = w.innerR + ((w.r - w.innerR) * b) / 40;
        if (!covered(w.cx + r * Math.sin(t), w.cy - r * Math.cos(t))) bare++;
      }
    const spill = frames
      .flatMap(corners)
      .map((p) => outside({ x: p.x - w.cx, y: p.y - w.cy }, w.startAngle, w.endAngle));
    return { bare: bare / 1600, spill: Math.max(...spill) };
  };

  const radialBars = (n: number): [string, WedgeNode[]] => {
    const cfg = sampleConfig("radar");
    cfg.radar = { bars: true };
    cfg.width = 480;
    cfg.height = 360;
    const values = Array.from({ length: n }, (_, i) => 3 + (i % 3));
    cfg.data = { categories: values.map((_, i) => `C${i}`), series: [{ name: "A", values }] };
    return [`radial bars of ${n}`, buildChart(cfg).nodes.filter((w) => w.kind === "wedge")];
  };
  const doughnut = (): [string, WedgeNode[]] => {
    const cfg = sampleConfig("doughnut");
    cfg.data = {
      categories: ["a", "b", "c", "d"],
      series: [{ name: "A", values: [80, 3, 2, 15] }],
    };
    return ["a doughnut with thin slices", buildChart(cfg).nodes.filter((w) => w.kind === "wedge")];
  };

  it.each([radialBars(6), radialBars(12), radialBars(16), radialBars(24), radialBars(36), doughnut()])(
    "covers its slice and keeps to it: %s",
    (_, wedges) => {
      expect(wedges.length).toBeGreaterThan(0);
      for (const w of wedges) {
        const { bare, spill } = fit(w);
        expect(bare).toBeLessThan(0.05);
        // Two edges bound a slice of under half a turn; a wider one has nothing beside it to stand in.
        if (w.endAngle - w.startAngle < 180) expect(spill).toBeLessThan(1.5);
      }
    },
  );
});
