import { describe, expect, it } from "vitest";
import { wedgeFanChord, wedgeFanSteps } from "../src/core/geometry";
import { wedgeFanFrame } from "../src/render/fan-geometry";

const wedge = { cx: 200, cy: 200, r: 150, innerR: 0, startAngle: 0, endAngle: 130 };
const { steps, step } = wedgeFanSteps(wedge.r, 130);

/** How far the triangle's tip and base stand from the centre along its own direction, and the base's width. */
const reach = (i: number) => {
  const f = wedgeFanFrame(wedge, i);
  const t = (f.mid * Math.PI) / 180;
  const along = (f.left + f.width / 2 - 200) * Math.sin(t) - (f.top + f.height / 2 - 200) * Math.cos(t);
  return { tip: along - f.height / 2, rim: along + f.height / 2, width: f.width, height: f.height };
};

describe("a solid slice drawn as a fan", () => {
  it("lets its middle pieces reach past the centre, so no background shows between their tips", () => {
    expect(steps).toBeGreaterThan(2);
    for (let i = 1; i < steps - 1; i++) {
      const { tip, rim, width, height } = reach(i);
      expect(tip, `piece ${i}`).toBeCloseTo(-2);
      expect(rim).toBeCloseTo(150);
      // At the rim's distance from the centre the triangle is as wide as it was.
      expect((width * 150) / height).toBeCloseTo(wedgeFanChord(150, step));
    }
  });

  it("leaves the two end pieces, which carry the slice's edges, where they were", () => {
    for (const i of [0, steps - 1]) {
      expect(reach(i).tip).toBeCloseTo(0);
      expect(reach(i).width).toBeCloseTo(wedgeFanChord(150, step));
    }
  });
});
