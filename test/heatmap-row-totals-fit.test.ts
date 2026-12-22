import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { RectNode, TextNode } from "../src/core/scene";

/**
 * The row totals were fitted to the strip's WIDTH only. Their box is the row,
 * but the figure is `fs` tall and centred in it, so on a row shorter than the
 * font the totals printed through each other and the first ones rose past the
 * top of the chart. The cell labels and row names were already bound by the
 * row pitch; the totals now are too, and are left out below the label floor.
 */
const inkY = (t: TextNode) => {
  const base = t.y + t.h / 2 + t.fontSize * 0.36;
  return { y0: base - t.fontSize * 0.8, y1: base + t.fontSize * 0.21 };
};
const heat = (rows: number, height: number, width = 320) => {
  const base: any = sampleConfig("heatmap");
  return buildChart({
    ...base,
    width,
    height,
    title: undefined,
    heatmap: { ...(base.heatmap ?? {}), totals: "row" },
    decorations: { ...(base.decorations ?? {}), segmentLabels: true },
    data: {
      categories: ["Q1", "Q2", "Q3", "Q4"],
      series: Array.from({ length: rows }, (_, i) => ({ name: `R${i}`, values: [10 + i, 20, 30, 40] })),
    },
  } as any);
};
const totals = (s: ReturnType<typeof heat>) =>
  s.nodes.filter((n): n is TextNode => n.kind === "text" && /^row-total-\d+$/.test(n.name ?? ""));

describe("heatmap row totals are bound by the row pitch", () => {
  it("do not print through each other on short rows, and stay on the canvas", () => {
    const s = heat(8, 120);
    const t = totals(s);
    expect(t.length, "the figures are legible at this size").toBe(8);
    for (let i = 1; i < t.length; i++)
      expect(inkY(t[i]).y0, `row-total-${i} ink starts above row-total-${i - 1}'s ink end`).toBeGreaterThanOrEqual(
        inkY(t[i - 1]).y1 - 0.01,
      );
    expect(inkY(t[0]).y0).toBeGreaterThanOrEqual(0);
    expect(inkY(t[t.length - 1]).y1).toBeLessThanOrEqual(s.height);
  });
  it("are left out, the grey boxes kept, when a row cannot hold a legible figure", () => {
    const s = heat(40, 120);
    expect(totals(s)).toHaveLength(0);
    expect(s.nodes.filter((n): n is RectNode => /^row-total-bg-\d+$/.test(n.name ?? ""))).toHaveLength(40);
  });
  it("keep the drawn size on rows that already hold it", () => {
    const t = totals(heat(4, 300));
    expect(t.length).toBe(4);
    expect(t.every((x) => x.fontSize === t[0].fontSize)).toBe(true);
    expect(t[0].fontSize).toBeCloseTo(sampleConfigFs() * 0.95, 5);
  });
});
function sampleConfigFs() {
  return (sampleConfig("heatmap") as any).style?.fontSize ?? 10;
}
