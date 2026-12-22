import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";

/** Bottom of a text box as drawn: its ink, which valign puts inside the box. */
describe("radar category labels at a large font", () => {
  for (const [w, h] of [
    [640, 360],
    [480, 300],
    [400, 400],
  ]) {
    it(`12 categories at 24pt stay inside a ${w}x${h} chart`, () => {
      const s = buildChart({
        kind: "radar",
        width: w,
        height: h,
        style: { fontSize: 24 },
        data: {
          categories: Array.from({ length: 12 }, (_, i) => `Cat ${i + 1}`),
          series: [{ name: "A", values: Array.from({ length: 12 }, (_, i) => 3 + (i % 5)) }],
        },
      } as any);
      const labels = (s.nodes as any[]).filter((n) => n.kind === "text" && /^cat-|^category-/.test(n.name ?? ""));
      expect(labels.length).toBeGreaterThan(0);
      for (const l of labels) {
        expect(l.y, `${l.name} top`).toBeGreaterThanOrEqual(-0.01);
        expect(l.y + l.h, `${l.name} bottom`).toBeLessThanOrEqual(h + 0.01);
      }
    });
  }
});
