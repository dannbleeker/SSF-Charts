import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";

/** Top of a middle-aligned label's ink: cap height above the baseline. */
const inkTop = (t: any) => t.y + t.h / 2 + t.fontSize * 0.36 - t.fontSize * 0.8;

describe("scatter and bubble y tick labels at a large font", () => {
  for (const kind of ["scatter", "bubble"]) {
    for (const fontSize of [18, 24, 32]) {
      it(`${kind} at ${fontSize}pt keeps the top tick label inside the chart`, () => {
        const pts = [1, 2, 3, 4, 5].map((v) => ({ x: v, y: v * 10, size: v }));
        const s = buildChart({
          kind,
          width: 320,
          height: 220,
          style: { fontSize },
          data: {
            categories: pts.map((p) => String(p.x)),
            series: [
              { name: "X", values: pts.map((p) => p.x) },
              { name: "Y", values: pts.map((p) => p.y) },
              ...(kind === "bubble" ? [{ name: "Size", values: pts.map((p) => p.size) }] : []),
            ],
          },
        } as any);
        const ticks = (s.nodes as any[]).filter((n) => n.kind === "text" && n.name === "y-axis");
        expect(ticks.length).toBeGreaterThan(0);
        for (const t of ticks) expect(inkTop(t), `tick ${t.text}`).toBeGreaterThanOrEqual(0);
      });
    }
  }
});
