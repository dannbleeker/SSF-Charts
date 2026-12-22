import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { tightBox } from "../src/core/collide";
import type { ChartConfig } from "../src/core/types";
import type { TextNode } from "../src/core/scene";

describe("combo secondary axis with no category names and no primary value axis", () => {
  for (const fontSize of [10, 12.6, 18]) {
    it(`its lowest tick stays on the canvas at ${fontSize}pt`, () => {
      const sc = buildChart({
        kind: "combo",
        secondaryAxis: true,
        width: 300,
        height: 540,
        style: { fontSize },
        data: {
          categories: ["A", "B", "C"],
          series: [
            { name: "S", values: [4, 5, 6] },
            { name: "L", values: [40, 50, 60], type: "line" },
          ],
        },
        decorations: { valueAxis: false, categoryAxis: false },
      } as unknown as ChartConfig);
      const ticks = sc.nodes.filter((n): n is TextNode => n.kind === "text" && n.name === "secondary-axis");
      expect(ticks.length).toBeGreaterThan(0);
      for (const t of ticks) {
        const b = tightBox(t);
        expect(b.y + b.h).toBeLessThanOrEqual(540 + 0.5);
      }
    });
  }
});
