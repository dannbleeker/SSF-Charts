import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { contrastRatio } from "../src/core/color";
import type { RectNode, TextNode } from "../src/core/scene";
import { inkOf } from "./helpers/label-ink";

// A combo line's value label kept the fixed chart ink wherever it was drawn, so a
// label over a violet column read 2.30:1 (1.27:1 on the dark palette). Over a
// column fill it now takes the ink the fill calls for.
// The weakest ink `contrastInk` ever picks over a palette fill is 2.69:1 (white on #e87ba4, a
// documented choice in scene.ts); the old fixed ink was 1.27:1 to 2.30:1 on the same fills.
const FLOOR = 2.6;
const DARK = { background: "#101418", text: "#f0f0f0", mutedText: "#b0b0b0" };
const combo = (w: number, h: number, col: number[], line: number[], color: string, style?: object) =>
  ({
    kind: "combo",
    width: w,
    height: h,
    style,
    data: {
      categories: col.map((_, i) => `C${i + 1}`),
      series: [
        { name: "Col", values: col, color },
        { name: "Ln", values: line, type: "line" },
      ],
    },
    decorations: { segmentLabels: true },
  }) as never;

/** Contrast of every combo label whose ink centre is over a column rect. */
function overColumn(cfg: never): { name: string; ratio: number }[] {
  const nodes = buildChart(cfg).nodes;
  const rects = nodes.filter((n) => n.kind === "rect" && /^(col|bar|seg)/.test(n.name ?? "")) as RectNode[];
  const out: { name: string; ratio: number }[] = [];
  for (const t of nodes.filter((n) => n.kind === "text" && /^combo-label/.test(n.name ?? "")) as TextNode[]) {
    const ink = inkOf(t);
    const cx = (ink.x0 + ink.x1) / 2;
    const cy = (ink.y0 + ink.y1) / 2;
    const r = rects.filter((q) => cx >= q.x && cx <= q.x + q.w && cy >= q.y && cy <= q.y + q.h).pop();
    if (r) out.push({ name: t.name as string, ratio: contrastRatio(t.color as string, r.fill as string) });
  }
  return out;
}

describe("a combo line's value label over a column", () => {
  it("is legible on the reported violet column, light and dark", () => {
    for (const style of [undefined, DARK]) {
      const got = overColumn(combo(480, 300, [100, 100], [50, 60], "#4a3aa7", style));
      expect(got.length).toBeGreaterThan(0);
      for (const g of got) expect(g.ratio, `${g.name} ${JSON.stringify(style)}`).toBeGreaterThanOrEqual(FLOOR);
    }
  });

  it("holds across fills, frames and line heights (sweep)", () => {
    const bad: string[] = [];
    for (const color of ["#4a3aa7", "#1baf7a", "#e87ba4", "#f4d03f", "#222222"])
      for (const [w, h] of [
        [480, 300],
        [640, 360],
        [400, 260],
      ])
        for (const line of [
          [50, 60],
          [20, 90],
          [95, 40],
        ])
          for (const style of [undefined, DARK])
            for (const g of overColumn(combo(w, h, [100, 100], line, color, style)))
              if (g.ratio < FLOOR)
                bad.push(`${color} ${w}x${h} ${line} ${style ? "dark" : "light"} ${g.name} ${g.ratio.toFixed(2)}`);
    expect(bad).toEqual([]);
  });
});
