import { describe, expect, it } from "vitest";
import { wedgeFanSteps } from "../src/core/geometry";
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
    const { steps } = wedgeFanSteps(r, span);
    expect(steps).toBeGreaterThan(1);
    for (let i = 0; i < steps; i++) {
      const frame = wedgeFanFrame(wedge, i);
      // The end pieces are the ones that show: a middle one may lap over its own slice only.
      for (const p of corners(frame))
        expect(outside(p, wedge.startAngle, wedge.endAngle), `piece ${i}`).toBeLessThan(1);
    }
  });
});
