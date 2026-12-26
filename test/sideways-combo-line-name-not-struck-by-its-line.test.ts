import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { tightBox } from "../src/core/collide";
import { lineMeetsBox } from "../src/core/layout/line-labels";
import type { LineNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/** The sideways combo wrote the line's name across the line itself, though the legend row at the top names it already. */
for (const secondaryAxis of [false, true])
  it(`sideways combo (secondaryAxis ${secondaryAxis}): the line's name on the chart is not drawn across its line`, () => {
    for (const width of [320, 480, 640, 960]) {
      const nodes = buildChart({
        kind: "combo",
        horizontal: true,
        secondaryAxis,
        width,
        height: (width * 5) / 8,
        data: {
          categories: ["North America", "Western Europe", "Asia Pacific", "Latin America"],
          series: [
            { name: "Product", values: [412, 336, 251, 98] },
            { name: "Services", values: [168, 174, 90, 41] },
            { name: "Operating margin %", values: [24.4, 19.1, 13.0, 9.6], type: "line" },
          ],
        },
        decorations: { totals: true, segmentLabels: true },
      } as ChartConfig).nodes;
      const legend = nodes.filter((n): n is TextNode => n.kind === "text" && /^legend-\d+$/.test(n.name ?? ""));
      expect(
        legend.some((t) => t.text === "Operating margin %"),
        `${width}: legend`,
      ).toBe(true);
      const lines = nodes.filter((n): n is LineNode => n.kind === "line" && /^combo-line-/.test(n.name ?? ""));
      expect(lines.length).toBeGreaterThan(0);
      for (const name of nodes.filter((n): n is TextNode => n.kind === "text" && n.name === "combo-series-label-0"))
        for (const l of lines) expect(lineMeetsBox(l, tightBox(name)), `${width} ${l.name}`).toBe(false);
    }
  });
