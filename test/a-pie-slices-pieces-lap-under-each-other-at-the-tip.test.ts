import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { buildHarveyBall } from "../src/core/elements";
import { wedgeFanChord, wedgeFanSteps } from "../src/core/geometry";
import type { WedgeNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import { wedgeFanFrame } from "../src/render/fan-geometry";

const wedge = { cx: 200, cy: 200, r: 150, innerR: 0, startAngle: 0, endAngle: 130, backed: true };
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
      // At the rim the triangle is as wide as it was.
      expect(width).toBeCloseTo(wedgeFanChord(150, step));
      expect(height).toBeCloseTo(152);
    }
  });

  it("leaves the two end pieces, which carry the slice's edges, where they were", () => {
    for (const i of [0, steps - 1]) {
      expect(reach(i).tip).toBeCloseTo(0);
      expect(reach(i).width).toBeCloseTo(wedgeFanChord(150, step));
    }
  });
});

describe("a slice with nothing painted behind its centre", () => {
  const pie = (extra: object) =>
    buildChart({
      kind: "pie",
      width: 480,
      height: 300,
      data: { categories: ["a", "b"], series: [{ name: "S", values: [3, 2] }] },
      ...extra,
    } as ChartConfig).nodes;
  const wedges = (nodes: ReturnType<typeof pie>) => nodes.filter((n): n is WedgeNode => n.kind === "wedge");

  it("keeps every piece off the far side of the centre", () => {
    const bare = [
      ...wedges(pie({ pie: { explode: [0] } })),
      ...wedges(pie({ kind: "doughnut", pie: { semi: true } })),
      ...wedges(buildHarveyBall(0.5).nodes),
    ];
    expect(bare.length).toBeGreaterThan(3);
    for (const w of bare) expect(w.backed).toBeUndefined();
    for (const w of wedges(pie({}))) expect(w.backed).toBe(true);
  });

  it("reaches less far on a small pie than on a large one", () => {
    const small = { ...wedge, r: 30 };
    expect(wedgeFanFrame(small, 1).height).toBeCloseTo(30.6);
  });
});
