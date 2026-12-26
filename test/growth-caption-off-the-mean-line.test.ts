import { describe, expect, it } from "vitest";
import { tightBox } from "../src/core/collide";
import { buildChart } from "../src/core/chart";
import type { LineNode, RectNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import { inkOf } from "./helpers/label-ink";

/** The growth caption kept off the other text only: a mean line ran through it, and it stood on a taller column beside its arrow. */
const chart = (values: number[], cagr: { from: number; to: number }, more: Partial<ChartConfig> = {}) =>
  buildChart({
    kind: "clustered",
    width: 480,
    height: 300,
    data: { categories: values.map((_, i) => `C${i}`), series: [{ name: "S", values }] },
    decorations: { totals: true, cagr, valueLines: [{ mode: "mean" }] },
    ...more,
  } as ChartConfig).nodes;

describe("the growth arrow's caption", () => {
  const low = [152, 86, 108, 154, 143, 7, 66, 94, 18, 24, 13, 134];
  it("keeps off the mean line", () => {
    let met = 0;
    for (const [height, fontSize] of [
      [200, 12],
      [240, 14],
    ])
      for (const from of [8, 9]) {
        const nodes = chart(low, { from, to: from + 1 }, { height, style: { fontSize } } as Partial<ChartConfig>);
        const cap = nodes.find((n) => n.name === "cagr-label") as TextNode;
        const mean = nodes.find((n) => n.name === "value-line-0") as LineNode;
        const ink = inkOf(cap);
        if (mean.y1 > ink.y0 && mean.y1 < ink.y1) met++;
      }
    expect(met).toBe(0);
  });
  it("keeps off the columns beside the arrow", () => {
    const nodes = chart(
      [27, 61, 107, 91, 54, 8, 101, 62, 70, 114, 63, 140],
      { from: 0, to: 1 },
      { width: 400, height: 250 },
    );
    const b = tightBox(nodes.find((n) => n.name === "cagr-label") as TextNode);
    const on = nodes.filter(
      (n): n is RectNode =>
        n.kind === "rect" && /^(seg|bar)-/.test(n.name ?? "") && n.x < b.x + b.w && n.x + n.w > b.x && n.y < b.y + b.h,
    );
    expect(on.map((n) => n.name)).toEqual([]);
  });
});
