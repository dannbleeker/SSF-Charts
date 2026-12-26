import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { overlaps, tightBox } from "../src/core/collide";
import { lineMeetsBox } from "../src/core/layout/line-labels";
import type { LineNode, RectNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/** A stacked column's number with no room beside a line's mark stayed under the mark and the line; it now moves up or down in its segment. */
it("upright combo: a segment's number stands clear of the line's marks and stretches, and of the line's own numbers", () => {
  const cats = ["FY21", "FY22", "FY23", "FY24", "FY25", "FY26"];
  const series = [
    { name: "Product", values: [250, 270, 285, 300, 320, 350] },
    { name: "Services", values: [170, 185, 205, 240, 265, 290] },
    { name: "Growth %", values: [4, 8.3, 7.7, 10.2, 8.3, 9.4], type: "line" },
  ];
  for (const [width, fontSize] of [
    [320, 10],
    [480, 12],
  ]) {
    const nodes = buildChart({
      kind: "combo",
      width,
      height: (width * 5) / 8,
      secondaryAxis: true,
      style: { fontSize },
      data: { categories: cats, series },
      decorations: { totals: true, segmentLabels: true },
    } as ChartConfig).nodes;
    const segs = nodes.filter((n): n is TextNode => n.kind === "text" && /^label-\d+-\d+$/.test(n.name ?? ""));
    const marks = nodes.filter((n): n is RectNode => n.kind === "rect" && /^combo-marker-/.test(n.name ?? ""));
    const lines = nodes.filter((n): n is LineNode => n.kind === "line" && /^combo-line-/.test(n.name ?? ""));
    const numbers = nodes.filter((n): n is TextNode => n.kind === "text" && /^combo-label-/.test(n.name ?? ""));
    expect(segs.length).toBeGreaterThan(8);
    for (const s of segs) {
      const b = tightBox(s);
      const at = `${width}: ${s.text} (${s.name})`;
      for (const m of marks) expect(overlaps(b, { x: m.x, y: m.y, w: m.w, h: m.h }), `${at} on a mark`).toBe(false);
      for (const l of lines) expect(lineMeetsBox(l, b), `${at} on ${l.name}`).toBe(false);
      for (const n of numbers) expect(overlaps(b, tightBox(n)), `${at} on the line's number ${n.text}`).toBe(false);
    }
  }
});
