import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { RectNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import { inkOf, overlappingPairs } from "./helpers/label-ink";

/**
 * A combo line's mark stands where its value puts it, which can be the middle of a column's own number: sideways the
 * marker and the line's number stood on "60" (Q1) and touched "76" (Q3), and the line's "12" was dropped for it.
 */
describe("a combo line over stacked columns with numbers", () => {
  const combo = (width: number, height: number, fontSize: number, horizontal: boolean): ChartConfig =>
    ({
      kind: "combo",
      horizontal,
      width,
      height,
      style: { fontSize },
      title: "Revenue and margin",
      valueAxisTitle: "Revenue (EUR million)",
      secondaryAxis: true,
      data: {
        categories: ["Q1", "Q2", "Q3", "Q4"],
        series: [
          { name: "Enterprise Software Licences", values: [120, 132, 144, 156] },
          { name: "Professional Services & Consulting", values: [60, 68, 76, 84] },
          { name: "Margin %", values: [12, 14, 15, 17], type: "line" },
        ],
      },
      decorations: { seriesLabels: true, valueAxis: true, categoryAxis: true, segmentLabels: true },
    }) as ChartConfig;

  const sizes: [number, number, number][] = [
    [320, 200, 10],
    [480, 300, 12],
    [640, 360, 14],
    [960, 540, 18],
  ];

  it.each(sizes.flatMap((s) => [true, false].map((h) => [...s, h] as [number, number, number, boolean])))(
    "keeps the column numbers off the marks and the line's numbers off them: %ix%i at %ipt, sideways %s",
    (w, h, fs, horizontal) => {
      const scene = buildChart(combo(w, h, fs, horizontal));
      const column = scene.nodes.filter((n): n is TextNode => n.kind === "text" && /^label-/.test(n.name ?? ""));
      const numbers = scene.nodes.filter((n): n is TextNode => n.kind === "text" && /^combo-label-/.test(n.name ?? ""));
      const marks = scene.nodes.filter((n): n is RectNode => n.kind === "rect" && /^combo-marker-/.test(n.name ?? ""));
      expect(column).toHaveLength(8);
      expect(marks).toHaveLength(4);
      // The line's four numbers are all still drawn.
      expect(numbers.map((n) => n.text)).toEqual(["12", "14", "15", "17"]);
      for (const t of column) {
        const ink = inkOf(t);
        for (const m of marks)
          expect(
            ink.x0 < m.x + m.w && ink.x1 > m.x && ink.y0 < m.y + m.h && ink.y1 > m.y,
            `${t.name} "${t.text}" on ${m.name}`,
          ).toBe(false);
      }
      expect(overlappingPairs(scene, (a, b) => /^combo-label-/.test(a + b))).toEqual([]);
    },
  );
});
