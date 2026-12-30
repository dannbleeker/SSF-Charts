/** A slice is a fan of thin triangles that meet in the centre, where each let background through: a pale, frayed tip. */
import { describe, expect, it } from "vitest";
import { wedgeFanSteps, wedgeUnderlays } from "../src/core/geometry";
import { officeShapesOf, type WedgeNode } from "../src/core/scene";
import { pieceCorner, wedgeUnderlayFrame } from "../src/render/fan-geometry";
import { isEngineName, nodeNameOf } from "../src/render/part-evidence";

const wedge = (span: number, r = 100): WedgeNode => ({
  kind: "wedge",
  cx: 200,
  cy: 200,
  r,
  innerR: 0,
  startAngle: 30,
  endAngle: 30 + span,
  fill: "#000000",
  name: "slice",
});
const SPANS = [30, 90, 120, 121, 180, 200, 270, 300, 350, 360];

describe("the wide triangles under a solid slice", () => {
  it.each(SPANS)("lie inside the slice and leave none of it near the centre bare (%i degrees)", (span) => {
    const unders = wedgeUnderlays(100, span);
    expect(unders.length).toBeGreaterThan(0);
    for (const u of unders) {
      expect(u.from).toBeGreaterThanOrEqual(0);
      if (span < 360) expect(u.to).toBeLessThanOrEqual(span + 1e-9);
      expect(u.to - u.from).toBeLessThanOrEqual(120 + 1e-9);
    }
    // Every direction of the slice, its two edges aside, is well inside one of them: no seam is covered by one only.
    for (let a = 1; a < span; a++) {
      const depth = Math.max(...unders.flatMap((u) => [a, a + 360].map((at) => Math.min(at - u.from, u.to - at))));
      expect(depth, `${a} degrees`).toBeGreaterThan(Math.min(14, Math.min(a, span - a) - 0.01));
    }
  });

  it("stands with its tip in the centre and both other corners on the rim", () => {
    const n = wedge(270);
    for (let k = 0; k < wedgeUnderlays(n.r, 270).length; k++) {
      const f = wedgeUnderlayFrame(n, k);
      const t = (f.mid * Math.PI) / 180;
      const x = f.left + f.width / 2 - n.cx;
      const y = f.top + f.height / 2 - n.cy;
      const along = x * Math.sin(t) - y * Math.cos(t);
      expect(along - f.height / 2).toBeCloseTo(0);
      expect(Math.hypot(f.width / 2, along + f.height / 2)).toBeCloseTo(n.r);
    }
  });

  it("is not drawn under a ring, or a slice one triangle draws", () => {
    expect(wedgeUnderlays(100, 90, 50)).toEqual([]);
    expect(wedgeUnderlays(100, 2)).toEqual([]);
  });

  it("counts among the shapes of the slice, and the first of them says where the chart stands", () => {
    const n = wedge(90);
    expect(officeShapesOf(n)).toBe(wedgeFanSteps(n.r, 90).steps + 1);
    const f = wedgeUnderlayFrame(n, 0);
    expect(pieceCorner(n, "slice-u0", true)).toEqual({ x: f.left, y: f.top });
  });
});

it("an underlay's name is one the engine knows as its own, and as its slice's", () => {
  expect(isEngineName("slice-0-u1")).toBe(true);
  expect(nodeNameOf("slice-0-u1")).toBe("slice-0");
});
