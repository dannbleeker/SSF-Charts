import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { LineNode, RectNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import { tightBox } from "../src/core/collide";
import { inkOf, sharedInk } from "./helpers/label-ink";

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

describe("a lifted total", () => {
  it("keeps 0.6 em of air to the text beside it, so it never reads as one line with it", () => {
    const s = buildChart(stacked(320, 200, true));
    const texts = s.nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text);
    for (const t of texts.filter((x) => /^total-\d+$/.test(x.name ?? ""))) {
      const a = inkOf(t);
      for (const o of texts.filter((x) => x !== t)) {
        const b = inkOf(o);
        if (b.y1 <= a.y0 || b.y0 >= a.y1) continue;
        const gap = Math.max(b.x0 - a.x1, a.x0 - b.x1);
        expect(gap >= t.fontSize * 0.6 || gap < 0 ? "" : `${t.text} beside ${o.text}`).toBe("");
      }
    }
  });
});

describe("a total lifted over a value line", () => {
  it("does not land on the growth arrow", () => {
    const base = sampleConfig("combo") as ChartConfig;
    const cfg = {
      ...base,
      width: 320,
      height: 200,
      decorations: { ...base.decorations, totals: true, valueLines: [{ mode: "mean" }], cagr: { from: 0, to: 3 } },
    } as ChartConfig;
    delete (cfg as { title?: string }).title;
    const s = buildChart(cfg);
    const arrow = s.nodes.find((n) => n.name === "cagr-line") as LineNode;
    const hit = s.nodes
      .filter((n): n is TextNode => n.kind === "text" && /^total-\d+$/.test(n.name ?? ""))
      .filter((t) => {
        const b = inkOf(t);
        for (let i = 0; i <= 400; i++) {
          const x = arrow.x1 + ((arrow.x2 - arrow.x1) * i) / 400;
          const y = arrow.y1 + ((arrow.y2 - arrow.y1) * i) / 400;
          if (x > b.x0 && x < b.x1 && y > b.y0 && y < b.y1) return true;
        }
        return false;
      })
      .map((t) => t.text);
    expect(hit).toEqual([]);
  });
});

describe("a total and the dotted level of a difference arrow", () => {
  it("are not drawn through each other", () => {
    const cfg: ChartConfig = {
      kind: "stacked",
      width: 480,
      height: 300,
      title: "Sales",
      data: {
        categories: ["2020", "2021", "2022", "2023"],
        series: [
          { name: "A", values: [40, 39, 50, 55] },
          { name: "B", values: [28, 26, 35, 35] },
        ],
      },
      decorations: { totals: true, difference: { from: 0, to: 3 } },
    };
    const s = buildChart(cfg);
    const line = s.nodes.find((n) => n.name === "diff-level") as LineNode;
    const total = s.nodes.find((n) => n.kind === "text" && n.text === "65") as TextNode;
    const ink = inkOf(total);
    expect(line.x1 < ink.x0 && line.x2 > ink.x1, "the level passes the column").toBe(true);
    expect(ink.y1).toBeLessThanOrEqual(line.y1);
    // The number inside the 2022 segment the level passes through steps off it too, and stays in its segment.
    const inBar = inkOf(s.nodes.find((n) => n.name === "label-1-2") as TextNode);
    const seg = s.nodes.find((n) => n.name === "seg-1-2") as { y: number; h: number };
    expect(line.y1 > inBar.y0 && line.y1 < inBar.y1).toBe(false);
    expect(inBar.y0).toBeGreaterThanOrEqual(seg.y);
    expect(inBar.y1).toBeLessThanOrEqual(seg.y + seg.h);
  });
});

describe("a waterfall's and a line's own numbers", () => {
  it.each([
    ["waterfall", [62, -8, 6, 5, -2, 63], [60, 66]],
    ["waterfall", [100, 40, -25, -18, -6, 91], [50, 120]],
    ["line", [48, 52, 55, 61, 66], [56]],
  ] as const)("step off a value line: %s %j", (kind, values, at) => {
    const s = buildChart({
      kind,
      width: 480,
      height: 300,
      title: "T",
      data: { categories: values.map((_, i) => `C${i}`), series: [{ name: "A", values: [...values] }] },
      ...(kind === "waterfall" ? { waterfall: { totalIndices: [0, values.length - 1] } } : {}),
      decorations: { segmentLabels: true, valueLines: at.map((value) => ({ mode: "value" as const, value })) },
    });
    const lines = s.nodes.filter((n): n is LineNode => n.kind === "line" && /^value-line-\d+$/.test(n.name ?? ""));
    const labels = s.nodes.filter((n): n is TextNode => n.kind === "text" && /^label-/.test(n.name ?? ""));
    expect(lines).toHaveLength(at.length);
    expect(labels).toHaveLength(values.length);
    for (const l of labels) for (const v of lines) expect(v.y1 > inkOf(l).y0 && v.y1 < inkOf(l).y1, l.text).toBe(false);
  });
});

it.each([{ values: [17, -7, 0, -18, -14] }, { values: [0, 11, -14, 7, -11] }])(
  "a waterfall's number does not step off the mean line onto the zero line: $values",
  ({ values }) => {
    const struck = (valueLine?: { mode: "mean" }) => {
      const data = { categories: ["a", "b", "c", "d", "e"], series: [{ name: "s", values }] };
      const decorations = { segmentLabels: true, valueLine };
      const nodes = buildChart({ kind: "waterfall", width: 480, height: 300, data, decorations } as ChartConfig).nodes;
      const zero = nodes.find((n) => n.name === "baseline") as LineNode;
      return nodes.filter((n) => {
        if (n.kind !== "text" || !/^label-/.test(n.name ?? "")) return false;
        const box = tightBox(n);
        return Math.abs(box.y + box.h / 2 - zero.y1) < n.fontSize * 0.36;
      }).length;
    };
    expect(struck({ mode: "mean" })).toBeLessThanOrEqual(struck());
  },
);

it("a number under both the mean line and the difference level leaves them, over one stroke of a line", () => {
  const s = buildChart({
    kind: "combo",
    width: 320,
    height: 200,
    data: {
      categories: ["C0", "C1", "C2", "C3", "C4"],
      series: [
        { name: "S0", values: [71835, 65690, null, 96964, 44406] },
        { name: "L", type: "line", values: [null, 92922, 39553, 51925, 99708] },
      ],
    },
    decorations: { segmentLabels: true, totals: true, valueLines: [{ mode: "mean" }], difference: { from: 0, to: 4 } },
  } as ChartConfig);
  const ink = inkOf(s.nodes.find((n): n is TextNode => n.name === "total-1")!);
  const level = s.nodes.filter((n): n is LineNode => n.kind === "line" && n.y1 === n.y2 && n.x2 - n.x1 > 100);
  expect(level.length).toBeGreaterThan(1);
  expect(level.filter((l) => l.y1 > ink.y0 && l.y1 < ink.y1 && l.x1 < ink.x1 && l.x2 > ink.x0)).toEqual([]);
});

describe("a total in the cut of a broken axis", () => {
  type Rows = Record<string, (number | null)[]>;
  const broken = (width: number, height: number, rows: Rows, axisBreak: ChartConfig["axisBreak"], d: object) => {
    const series = Object.entries(rows).map(([name, values]) => ({ name, values }));
    const categories = series[0].values.map((_, i) => `C${i}`);
    const decorations = { totals: true, ...d };
    return buildChart({ kind: "stacked", width, height, data: { categories, series }, axisBreak, decorations });
  };
  const THREE: Rows = { S0: [94, 13, 67], S1: [15, 22, 18], S2: [38, 60, 65] };
  const ROW: Rows = {
    S0: [48.16, 73.72, 78.19, 65.59, 79.19, 64.32, 6.95],
    S1: [8.28, 89.66, 73.21, 99.99, 76.73, 98.13, 10.84],
  };
  const SEVEN: Rows = {
    S0: [40, 5, 2, 38, 32, 95, 5],
    S1: [41, 12, 35, 18, 44, 21, 31],
    S2: [71, 25, 91, 28, 83, 63, 6],
  };
  const EIGHT: Rows = {
    S0: [4370.42, 4311.39, 4933.59, 9372.43, 6631.75, 1000.24, 2605.65, 7358.91],
    S1: [2167.71, 7493.3, 9112.35, 2295.16, 9712.7, 1904.93, 2871, 6144.39],
  };
  const line = (value: number) => ({ valueLines: [{ mode: "value", value }] });
  it.each([
    ["with segment labels", broken(320, 450, THREE, { from: 8, to: 101 }, { segmentLabels: true, ...line(46) })],
    ["without them", broken(320, 450, THREE, { from: 8, to: 101 }, { segmentLabels: false, ...line(46) })],
    ["beside the line's own number", broken(320, 450, ROW, { from: 25.4, to: 71.68 }, line(57.045))],
    ["in a row of seven", broken(480, 300, SEVEN, { from: 35, to: 149 }, { segmentLabels: true, ...line(95) })],
    [
      "by a level of the difference arrow",
      broken(480, 500, EIGHT, { from: 2054.99, to: 12231.83 }, { segmentLabels: true, difference: { from: 0, to: 7 } }),
    ],
  ])("%s: no value line, dotted level or line of the cut runs through it", (_, { nodes }) => {
    const band = nodes.find((n): n is RectNode => n.kind === "rect" && n.name === "axis-break")!;
    const cut = [band.y, band.y + band.h].map((y1) => ({ name: "the cut", x1: band.x, x2: band.x + band.w, y1 }));
    const levels = [
      ...nodes.filter((n): n is LineNode => n.kind === "line" && /^(value-line-\d|diff-level)/.test(n.name!)),
      ...cut,
    ];
    expect(levels.length).toBeGreaterThan(2);
    const totals = nodes.filter((n): n is TextNode => n.kind === "text" && /^total-\d/.test(n.name ?? ""));
    for (const t of totals) {
      const ink = inkOf(t);
      const by = levels.filter((l) => l.x1 < ink.x1 && l.x2 > ink.x0 && l.y1 > ink.y0 && l.y1 < ink.y1);
      expect(by.map((l) => `${t.text} by ${l.name}`)).toEqual([]);
    }
  });
});

it("a value line's number with no free place covers a column, and no other number", () => {
  const { nodes } = buildChart({
    kind: "stacked",
    width: 320,
    height: 300,
    data: {
      categories: ["C0", "C1", "C2", "C3", "C4", "C5"],
      series: [
        { name: "S0", values: [6.51, 31.85, 67.89, 92.2, 56.07, 21.68] },
        { name: "S1", values: [90.55, 85.88, 50.54, 52.52, 29.62, 98.12] },
      ],
    },
    axisBreak: { from: 43.51, to: 100.39 },
    decorations: {
      segmentLabels: false,
      totals: true,
      valueLines: [{ mode: "value", value: 79.774 }],
      difference: { from: 0, to: 5 },
    },
  });
  const texts = nodes.filter((n): n is TextNode => n.kind === "text");
  const own = texts.find((t) => t.name === "value-line-label-0")!;
  expect(texts.filter((t) => t !== own && sharedInk(t, own) > 1).map((t) => t.name)).toEqual([]);
});

it("a number by two level lines at one height does not step onto the zero line", () => {
  const { nodes } = buildChart({
    kind: "waterfall",
    width: 720,
    height: 300,
    data: {
      categories: ["C0", "C1", "C2"],
      series: [
        { name: "S0", values: [-527.63, 637.37, -3396.3] },
        { name: "S1", values: [-2617.65, 3443.16, 4872.3] },
        { name: "S2", values: [587.15, 2249.96, -2114.18] },
        { name: "S3", values: [-3559.88, 1073.37, 2583.25] },
      ],
    },
    decorations: {
      segmentLabels: true,
      totals: true,
      valueLines: [{ mode: "mean" }, { mode: "value", value: 1760.34 }],
      difference: { from: 0, to: 2, fromValueLine: 0 },
    },
  });
  const ink = inkOf(nodes.find((n): n is TextNode => n.kind === "text" && n.name === "label-2-s0")!);
  const zero = nodes.find((n): n is LineNode => n.kind === "line" && n.name === "baseline")!;
  expect(zero.y1 > ink.y0 && zero.y1 < ink.y1).toBe(false);
});

describe("a number of a bar under the cut of an axis break", () => {
  const cut = (
    kind: ChartConfig["kind"],
    values: number[],
    width: number,
    from: number,
    to: number,
    difference?: object,
  ) =>
    buildChart({
      kind,
      width,
      height: 300,
      data: { categories: values.map((_, i) => `C${i}`), series: [{ name: "S", values }] },
      decorations: { totals: true, segmentLabels: true, valueLines: [{ mode: "mean" }], difference },
      axisBreak: { from, to },
    } as ChartConfig).nodes;
  const under = (nodes: ReturnType<typeof cut>, name: string) => {
    const band = nodes.find((n) => n.name === "axis-break") as RectNode;
    const ink = inkOf(nodes.find((n) => n.name === name) as TextNode);
    return ink.y0 > band.y;
  };
  it("stays under it, though a dotted level runs close over it", () => {
    expect(under(cut("stacked", [24, 1023, 51, 8], 480, 60, 450, { from: 2, to: 3 }), "total-3")).toBe(true);
  });
  it("stays with the bar of a waterfall", () => {
    expect(under(cut("waterfall", [24, 1023, -990, 8, 30], 480, 45, 400), "label-0")).toBe(true);
  });
});
