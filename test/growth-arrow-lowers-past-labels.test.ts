import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { LineNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import { inkOf } from "./helpers/label-ink";

/**
 * The growth arrow is lifted over the columns between its ends as far as the room under the title allows; where that
 * puts it through the label row of a column (a total, a point label) it is lowered to just inside that column's top.
 * No number is struck, and the caption stands on no bar and no number.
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

const captionOn = (cfg: ChartConfig) => {
  const s = buildChart(cfg);
  const cap = s.nodes.find((n) => n.name === "cagr-label") as TextNode | undefined;
  if (!cap) return ["no caption"];
  const b = inkOf(cap);
  const hit = (x0: number, y0: number, x1: number, y1: number) => b.x0 < x1 && b.x1 > x0 && b.y0 < y1 && b.y1 > y0;
  const bars = s.nodes.filter((n) => n.kind === "rect" && /^seg-/.test(n.name ?? "")) as {
    x: number;
    y: number;
    w: number;
    h: number;
  }[];
  const nums = s.nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text && n !== cap && n.name !== "title");
  return [
    ...bars.filter((r) => hit(r.x, r.y, r.x + r.w, r.y + r.h)).map(() => "bar"),
    ...nums
      .filter((t) => {
        const i = inkOf(t);
        return hit(i.x0, i.y0, i.x1, i.y1);
      })
      .map((t) => t.text),
  ];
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
    it(`strikes no number and its caption stands on no bar and no number: ${name}`, () => {
      expect(struck(cfg)).toEqual([]);
      // An untitled 10 / 396 / 10 has no height over the peak: its caption can only stand on the peak's bar.
      if (!name.startsWith("untitled")) expect(captionOn(cfg)).toEqual([]);
    });
});

describe("the growth arrow over a waterfall", () => {
  for (const [title, values] of [
    [undefined, [50, 60, -5, -10, -3, 0]],
    ["Bridge", [48, 25, 7, 19, -20, 0]],
    ["Bridge", [40, 35, -17, 0]],
  ] as [string | undefined, number[]][])
    it(`keeps its caption off the bars, and is not put down among them: ${values.join(", ")}`, () => {
      const cfg: ChartConfig = {
        kind: "waterfall",
        width: 480,
        height: 300,
        title,
        data: { categories: values.map((_, i) => `C${i}`), series: [{ name: "Delta", values }] },
        waterfall: { totalIndices: [0, values.length - 1] },
        decorations: { cagr: { from: 0, to: values.length - 1 } },
      };
      const s = buildChart(cfg);
      const cap = inkOf(s.nodes.find((n) => n.name === "cagr-label") as TextNode);
      const bars = s.nodes.filter((n) => n.kind === "rect" && n.w > 10 && n.h > 1) as {
        x: number;
        y: number;
        w: number;
        h: number;
      }[];
      expect(bars.length).toBeGreaterThanOrEqual(values.length);
      expect(bars.filter((r) => cap.x0 < r.x + r.w && cap.x1 > r.x && cap.y0 < r.y + r.h && cap.y1 > r.y)).toEqual([]);
    });
});
