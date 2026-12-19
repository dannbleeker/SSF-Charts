import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";

// A big bubble near the edge of the plot used to be pulled inward by the frame
// clamp, so its position stopped encoding its value: Y=20 was drawn above Y=23.
// The axes are padded by the largest radius instead, so nothing needs clamping.
describe("bubble positions are exact", () => {
  const cfg = (width: number, height: number) =>
    ({
      kind: "bubble",
      width,
      height,
      data: {
        categories: Array.from({ length: 13 }, (_, i) => "Pt" + i),
        series: [
          { name: "X", values: [23, 20, 33, 28, 11, 33, 12, 17, 55, 34, 45, 37, 55] },
          { name: "Y", values: [20, 81, 65, 66, 38, 88, 64, 73, 37, 23, 87, 46, 48] },
          { name: "Size", values: [42, 15, 29, 25, 7, 21, 20, 20, 34, 37, 40, 5, 35] },
          { name: "Group", values: [1, 2, 3, 1, 2, 3, 1, 2, 3, 1, 2, 3, 1] },
        ],
      },
    }) as never;
  for (const [w, h] of [
    [960, 540],
    [480, 300],
    [320, 240],
  ]) {
    it(`a lower Y is drawn lower, and X likewise (${w}x${h})`, () => {
      const sc = buildChart(cfg(w, h));
      const drawn = sc.nodes.filter((n) => /^point-\d+$/.test(n.name ?? "")) as unknown as {
        name: string;
        cx: number;
        cy: number;
      }[];
      const pts: { cx: number; cy: number }[] = [];
      for (const d of drawn) pts[Number(d.name.slice("point-".length))] = d;
      const ys = [20, 81, 65, 66, 38, 88, 64, 73, 37, 23, 87, 46, 48];
      const xs = [23, 20, 33, 28, 11, 33, 12, 17, 55, 34, 45, 37, 55];
      expect(pts.length).toBe(13);
      for (let i = 0; i < 13; i++)
        for (let j = 0; j < 13; j++) {
          if (ys[i] < ys[j]) expect(pts[i].cy, `Y ${ys[i]} below Y ${ys[j]}`).toBeGreaterThan(pts[j].cy);
          if (xs[i] < xs[j]) expect(pts[i].cx, `X ${xs[i]} left of X ${xs[j]}`).toBeLessThan(pts[j].cx);
        }
    });
  }
});
