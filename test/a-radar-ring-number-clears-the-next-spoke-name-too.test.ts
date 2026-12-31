import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { tightBox } from "../src/core/collide";
import type { ChartConfig } from "../src/core/types";
import type { TextNode } from "../src/core/scene";

// A ring number moved down off one spoke's name is checked against the next one too.

const names = ["Sales", "Marketing", "Operations", "Finance", "IT", "Human resources"].concat([
  "Research",
  "Legal",
  "Support",
  "Logistics",
  "Procurement",
  "Quality",
]);

describe("radial bars with twelve spokes and long ring numbers", () => {
  it("lays no ring number on a spoke's name", () => {
    const { nodes } = buildChart({
      kind: "radar",
      width: 360,
      height: 240,
      style: { fontSize: 12 },
      radar: { bars: true },
      numberFormat: { suffix: " million DKK" },
      data: {
        categories: names,
        series: [{ name: "Budget", values: names.map((_, i) => Math.round(90 * (0.3 + ((i * 7) % 10) / 14))) }],
      },
    } as unknown as ChartConfig);
    const texts = nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text);
    const spokes = texts.filter((n) => n.name?.startsWith("category-")).map(tightBox);
    for (const tick of texts.filter((n) => n.name?.startsWith("tick-"))) {
      const a = tightBox(tick);
      const on = spokes.filter((b) => a.x < b.x + b.w && a.x + a.w > b.x && a.y < b.y + b.h && a.y + a.h > b.y);
      expect(on, tick.text).toEqual([]);
    }
  });
});
