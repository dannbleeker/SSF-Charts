import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { tightBox } from "../src/core/collide";
import type { TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/**
 * Two numbers at one height stood edge to edge ("250" then "4", "19" then "490"): the column number was slid beside the line's
 * mark and the total was lifted just past the line's number, each clear by a point or two. A gap a space wide (0.4 of the
 * font size) is kept wherever there is a place that gives it.
 */
const cats = ["FY21", "FY22", "FY23", "FY24", "FY25", "FY26"];
const series = [
  { name: "Product", values: [250, 270, 285, 300, 320, 350] },
  { name: "Services", values: [170, 185, 205, 240, 265, 290] },
  { name: "Growth %", values: [4, 8.3, 7.7, 10.2, 8.3, 9.4], type: "line" },
  { name: "Margin %", values: [21, 22, 19, 24, 25, 26], type: "line" },
  { name: "Share %", values: [14, 15, 15, 16, 18, 19], type: "line" },
];

const texts = (cfg: ChartConfig, re: RegExp) =>
  buildChart(cfg).nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text && re.test(n.name ?? ""));

/** The horizontal gap between two numbers whose ink shares a height, or undefined where they stand at different heights. */
function gapAtOneHeight(a: TextNode, b: TextNode): number | undefined {
  const p = tightBox(a);
  const q = tightBox(b);
  const inkY = (t: typeof p, n: TextNode) => [t.y + n.fontSize * 0.2, t.y + n.fontSize * 1.2];
  const [a0, a1] = inkY(p, a);
  const [b0, b1] = inkY(q, b);
  if (a1 <= b0 || b1 <= a0) return undefined;
  return Math.max(q.x - (p.x + p.w), p.x - (q.x + q.w));
}

describe("combo numbers keep a space apart", () => {
  it("upright: a column's number beside a line's number is a space off it", () => {
    const fontSize = 14;
    const cfg = {
      kind: "combo",
      width: 640,
      height: 360,
      secondaryAxis: true,
      style: { fontSize },
      data: { categories: cats, series },
      decorations: { totals: true, segmentLabels: true },
    } as ChartConfig;
    const columns = texts(cfg, /^label-\d+-\d+$/);
    const lines = texts(cfg, /^combo-label-/);
    let pairs = 0;
    for (const c of columns)
      for (const l of lines) {
        if (c.name!.split("-")[2] !== l.name!.split("-")[3]) continue;
        pairs++;
        // A pair at different heights is fine, so is one far apart; the pair "250" and "4" was at one height and 0.05 pt apart.
        const gap = gapAtOneHeight(c, l);
        if (gap === undefined) continue;
        expect(gap, `${c.name} "${c.text}" and ${l.name} "${l.text}"`).toBeGreaterThanOrEqual(fontSize * 0.4 - 0.01);
      }
    expect(pairs).toBeGreaterThan(20);
  });

  it("sideways: a total stands a space past the line's number in its row", () => {
    const fontSize = 18;
    const cfg = {
      kind: "combo",
      width: 960,
      height: 540,
      horizontal: true,
      secondaryAxis: true,
      style: { fontSize },
      data: { categories: cats, series: series.slice(0, 4) },
      decorations: { totals: true, segmentLabels: true },
    } as ChartConfig;
    const totals = texts(cfg, /^total-\d+$/);
    const lines = texts(cfg, /^combo-label-/);
    let pairs = 0;
    for (const t of totals)
      for (const l of lines) {
        if (t.name!.split("-")[1] !== l.name!.split("-")[3]) continue;
        const gap = gapAtOneHeight(t, l);
        if (gap === undefined) continue;
        pairs++;
        expect(gap, `${t.name} "${t.text}" and ${l.name} "${l.text}"`).toBeGreaterThanOrEqual(fontSize * 0.4 - 0.01);
      }
    expect(pairs).toBeGreaterThan(0);
  });
});
