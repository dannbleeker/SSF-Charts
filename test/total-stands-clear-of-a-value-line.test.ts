import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { LineNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import { inkOf } from "./helpers/label-ink";

/**
 * A column total a value line crossed was read through the line, with or without an Error row lifting it. It stands
 * just over the line instead where that place is clear.
 */
const stacked = (w: number, h: number, error: boolean) => {
  const base = sampleConfig("stacked") as ChartConfig;
  return {
    ...base,
    width: w,
    height: h,
    data: error
      ? { ...base.data, series: [...base.data.series, { name: "Error", values: base.data.categories.map(() => 4) }] }
      : base.data,
    decorations: { ...base.decorations, totals: true, valueLines: [{ mode: "mean" }] },
  } as ChartConfig;
};

describe("a total and a value line", () => {
  for (const error of [false, true])
    for (const [w, h] of [
      [480, 300],
      [320, 200],
    ])
      it(`are not drawn through each other: ${error ? "with" : "without"} an Error row, ${w}x${h}`, () => {
        const s = buildChart(stacked(w, h, error));
        const line = s.nodes.find((n) => /^value-line-\d+$/.test(n.name ?? "")) as LineNode;
        const struck = s.nodes
          .filter((n): n is TextNode => n.kind === "text" && /^total-\d+$/.test(n.name ?? ""))
          .filter((t) => {
            const ink = inkOf(t);
            return line.y1 > ink.y0 && line.y1 < ink.y1 && line.x1 < ink.x1 && line.x2 > ink.x0;
          })
          .map((t) => t.text);
        expect(struck).toEqual([]);
      });
});
