import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { LineNode, RectNode, TextNode } from "../src/core/scene";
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

describe("the plot makes room for the growth arrow", () => {
  const box = (n: { x: number; y: number; w: number; h: number }, x1: number, x2: number, y: (x: number) => number) =>
    n.x < x2 && n.x + n.w > x1 && y(n.x + n.w / 2) > n.y && y(n.x + n.w / 2) < n.y + n.h;
  const chart = (
    kind: "stacked" | "waterfall",
    values: number[],
    w: number,
    h: number,
    extra: Partial<ChartConfig> = {},
  ) =>
    buildChart({
      kind,
      width: w,
      height: h,
      data: { categories: values.map((_, i) => `C${i}`), series: [{ name: "A", values }] },
      ...(kind === "waterfall" ? { waterfall: { totalIndices: [0, values.length - 1] } } : {}),
      decorations: { totals: true, cagr: { from: 0, to: values.length - 1 } },
      ...extra,
    });
  const struck = (s: ReturnType<typeof buildChart>) => {
    const a = s.nodes.find((n) => n.name === "cagr-line") as LineNode;
    const y = (x: number) => a.y1 + ((a.y2 - a.y1) * (x - a.x1)) / (a.x2 - a.x1);
    return s.nodes.filter((n) => n.kind === "rect" && /^(seg|bar)-/.test(n.name ?? "") && box(n, a.x1, a.x2, y)).length;
  };
  for (const [w, h] of [
    [480, 300],
    [320, 200],
  ])
    it(`no bar is struck at ${w}x${h}`, () => {
      for (const v of [
        [121, 140, 148, 103],
        [102, 142, 101, 83],
        [40, 90, 70, 95, 60],
        [10, 396, 10],
      ])
        expect(struck(chart("stacked", v, w, h)), v.join()).toBe(0);
      for (const v of [
        [35, 2, 9, 12, -4, -2, 0],
        [82, 18, -1, 0],
        [43, 16, -21, 17, 0],
        [100, 40, -25, -18, -6, 0],
      ])
        expect(struck(chart("waterfall", v, w, h, { title: "Bridge" })), v.join()).toBe(0);
    });

  it("keeps the plot of a chart whose maximum is set, and ignores a room written into a config", () => {
    const top = (s: ReturnType<typeof buildChart>) =>
      Math.min(
        ...s.nodes.filter((n) => n.kind === "rect" && /^seg-/.test(n.name ?? "")).map((n) => (n as { y: number }).y),
      );
    const v = [40, 90, 70, 95, 60];
    const pinned = { scale: { min: 0, max: 95 } };
    const plain = chart("stacked", v, 480, 300, { ...pinned, decorations: { totals: true, cagr: { from: 0, to: 1 } } });
    expect(top(chart("stacked", v, 480, 300, pinned))).toBe(top(plain));
    const forged = { totals: true, arrowRoom: 90 };
    expect(top(chart("stacked", v, 480, 300, { decorations: forged }))).toBe(
      top(chart("stacked", v, 480, 300, { decorations: { totals: true } })),
    );
  });
});

describe("room for an arrow that is not there, or that a Mekko has no title's row for", () => {
  it("a combo's growth on a line with its own axis draws no arrow and keeps its plot", () => {
    const top = (cagr: boolean) => {
      const s = buildChart({
        kind: "combo",
        width: 480,
        height: 300,
        title: "T",
        secondaryAxis: true,
        combo: { lineSeries: [1] },
        data: {
          categories: Array.from({ length: 6 }, (_, i) => `M${i}`),
          series: [
            { name: "a", values: [62, 58, 150, 92, 81, 104] },
            { name: "b", values: [2, 3, 6, 5, 6, 8] },
          ],
        },
        decorations: { totals: true, ...(cagr ? { cagr: { from: 0, to: 5, series: 1 } } : {}) },
      } as ChartConfig);
      expect(s.nodes.some((n) => n.name === "cagr-line")).toBe(false);
      return (s.nodes.find((n) => n.name === "seg-0-2") as { y: number }).y;
    };
    expect(top(true)).toBeCloseTo(top(false), 5);
  });

  it.each([undefined, { from: 0, to: 2 }])(
    "an untitled Mekko's caption stands clear over its arrow, difference %j",
    (difference) => {
      const s = buildChart({
        kind: "mekko",
        width: 480,
        height: 300,
        data: { categories: ["A", "B", "C"], series: [{ name: "x", values: [84, 110, 70] }] },
        decorations: { cagr: { from: 0, to: 2 }, difference },
      } as ChartConfig);
      const line = s.nodes.find((n) => n.name === "cagr-line") as LineNode;
      const cap = s.nodes.find((n) => n.name === "cagr-label") as { y: number; h: number };
      expect(cap.y + cap.h).toBeLessThanOrEqual(Math.min(line.y1, line.y2));
    },
  );
});

describe("a growth arrow whose own series lies under another", () => {
  it.each(["line", "stacked", "clustered"] as const)("ends over the highest mark at its two ends: %s", (kind) => {
    for (const [width, height] of [
      [480, 300],
      [640, 400],
      [960, 540],
    ]) {
      const s = buildChart({
        kind,
        width,
        height,
        title: "Cost first",
        data: {
          categories: ["2019", "2020", "2021", "2022", "2023", "2024"],
          series: [
            { name: "Cost", values: [80, 90, 100, 110, 115, 120] },
            { name: "Revenue", values: [100, 120, 150, 140, 180, 210] },
          ],
        },
        decorations: { segmentLabels: true, cagr: { from: 0, to: 5, series: 0 } },
      } as ChartConfig);
      const line = s.nodes.find((n) => n.name === "cagr-line") as LineNode;
      const last = s.nodes.find((n) => n.name === (kind === "line" ? "marker-1-5" : "seg-1-5")) as { y: number };
      expect(line.y2, `${width}x${height}`).toBeLessThan(last.y - 5);
    }
  });
});

describe("a growth arrow onto a measured zero", () => {
  it.each(["line", "stacked", "clustered"] as const)("passes over the columns between: %s", (kind) => {
    const s = buildChart({
      kind,
      width: 480,
      height: 300,
      data: { categories: ["A", "B", "C", "D"], series: [{ name: "S", values: [100, 140, 90, 0] }] },
      decorations: { cagr: { from: 0, to: 3 } },
    } as ChartConfig);
    const a = s.nodes.find((n) => n.name === "cagr-line") as LineNode;
    const mark = s.nodes.find((n) => n.name === (kind === "line" ? "marker-0-1" : "seg-0-1")) as RectNode;
    const x = mark.x + mark.w / 2;
    expect(a.y1 + ((a.y2 - a.y1) * (x - a.x1)) / (a.x2 - a.x1)).toBeLessThan(mark.y);
  });
});
