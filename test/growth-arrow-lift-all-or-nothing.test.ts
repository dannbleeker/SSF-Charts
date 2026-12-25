import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { LineNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import { inkOf } from "./helpers/label-ink";

/**
 * The growth arrow is lifted over the columns between its ends all the way, with the clearance the labels standing
 * over a column need, or not at all; a part lift ended on the peak's number.
 */
const months = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];
const year = [62, 58, 66, 71, 69, 74, 150, 92, 81, 88, 95, 104];
const make = (kind: string, values: number[], cats: string[], titled: boolean, extra = {}) => {
  const base = sampleConfig(kind as never) as ChartConfig;
  const two = kind === "line" || kind === "combo";
  const c = {
    ...base,
    width: 480,
    height: 300,
    data: {
      categories: cats,
      series: two
        ? [
            { name: "Revenue", values },
            { name: "Budget", values: values.map((x) => x * 0.95) },
          ]
        : [{ name: "Revenue", values }],
    },
    decorations: { ...base.decorations, totals: true, cagr: { from: 0, to: cats.length - 1 }, ...extra },
  } as ChartConfig;
  if (titled) c.title = "Monthly revenue";
  else delete (c as { title?: string }).title;
  return c;
};
const struck = (cfg: ChartConfig) => {
  const s = buildChart(cfg);
  const a = s.nodes.find((n) => n.name === "cagr-line") as LineNode;
  return s.nodes
    .filter((n): n is TextNode => n.kind === "text" && !!n.text && n.name !== "cagr-label")
    .filter((t) => {
      const b = inkOf(t);
      for (let i = 0; i <= 400; i++) {
        const x = a.x1 + ((a.x2 - a.x1) * i) / 400;
        const y = a.y1 + ((a.y2 - a.y1) * i) / 400;
        if (x > b.x0 && x < b.x1 && y > b.y0 && y < b.y1) return true;
      }
      return false;
    })
    .map((t) => t.text);
};

describe("the growth arrow over columns with a peak", () => {
  for (const [name, cfg] of [
    ["stacked", make("stacked", year, months, true)],
    ["clustered", make("clustered", year, months, true)],
    ["line with point labels", make("line", year, months, true, { segmentLabels: true })],
    ["combo with point labels", make("combo", year, months, true, { segmentLabels: true })],
    ["a spike of 700", make("clustered", [10, 12, 11, 700, 13, 12, 14, 15], months.slice(0, 8), true)],
    ["untitled 10 / 396 / 10", make("clustered", [10, 396, 10], ["A", "B", "C"], false)],
  ] as const)
    it(`strikes no number: ${name}`, () => {
      expect(struck(cfg)).toEqual([]);
    });
});
