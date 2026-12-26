import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { TextNode } from "../src/core/scene";
import type { ChartConfig, ChartKind } from "../src/core/types";
import { inkOf } from "./helpers/label-ink";

/** The unit over the value axis ("EURm") was printed on the axis's top number: across it on an untitled area or waterfall chart, touching it on the rest. */
describe("the value axis's title", () => {
  const kinds: ChartKind[] = ["line", "area", "waterfall", "boxplot", "violin", "candlestick", "stacked", "combo"];
  it.each(kinds)("stands clear over the top number: %s", (kind) => {
    for (const title of [undefined, "Monthly sales"])
      for (const [width, height] of [
        [320, 200],
        [480, 300],
        [960, 540],
      ])
        for (const fontSize of [10, 14]) {
          const values = [4, 10, 8, 12, 16, 20];
          const nodes = buildChart({
            kind,
            title,
            width,
            height,
            style: { fontSize },
            valueAxisTitle: "EURm",
            data: {
              categories: ["a", "b", "c", "d", "e", "f"],
              series: [1, 0.7, 0.6, 0.65].map((k, i) => ({ name: `S${i}`, values: values.map((v) => v * k) })),
            },
            decorations: { valueAxis: true, totals: true },
          } as ChartConfig).nodes.filter((n): n is TextNode => n.kind === "text");
          const unit = nodes.find((n) => n.name === "value-axis-title")!;
          const ticks = nodes.filter((n) => n.name === "value-axis");
          expect(ticks.length).toBeGreaterThan(1);
          const at = `${title ?? "untitled"} ${width} at ${fontSize}pt`;
          expect(inkOf(unit).y0, at).toBeGreaterThanOrEqual(0);
          expect(inkOf(unit).y1, at).toBeLessThan(Math.min(...ticks.map((t) => inkOf(t).y0)));
        }
  });
});
