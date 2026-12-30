// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { buildChart, valueExtent } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { rescaleCharts } from "../src/taskpane/same-scale";

const paints = (cfg: ChartConfig, color: string) =>
  buildChart(cfg).nodes.some((n) => (n as { fill?: string }).fill === color);

const data = (type?: "line" | "marker"): ChartConfig["data"] => ({
  categories: ["a", "b", "c"],
  series: [
    ...(type ? [{ name: "Cols", values: [5, 6, 7] }] : []),
    { name: "L", type, values: [4, 6, 5], colors: ["#123456", null, null] },
    ...(type ? [] : [{ name: "M", values: [3, 4, 6] }]),
  ],
});
const size = { width: 480, height: 300 };

describe("a cell's own colour on a line's point", () => {
  const cases: [string, ChartConfig][] = [
    ["a combo line", { ...size, kind: "combo", data: data("line") }],
    ["a combo marker", { ...size, kind: "combo", data: data("marker") }],
    ["a horizontal combo", { ...size, kind: "combo", horizontal: true, data: data("line") }],
    ["a slope chart", { ...size, kind: "line", decorations: { slope: true }, data: data() }],
    ["a bump chart", { ...size, kind: "line", decorations: { bump: true }, data: data() }],
    ["a sparkline", { ...size, kind: "line", decorations: { sparkline: true }, data: data() }],
  ];
  it.each(cases)("is painted on %s", (_, cfg) => {
    expect(paints(cfg, "#123456")).toBe(true);
  });
});

const chart = (values: number[], min?: number, kind: ChartConfig["kind"] = "line", logScale = false): ChartConfig => ({
  kind,
  width: 480,
  height: 320,
  scale: min === undefined ? undefined : { min },
  logScale,
  data: { categories: values.map((_, i) => `C${i}`), series: [{ name: "S", values }] },
});
const scalesAfter = (cfgs: ChartConfig[]) =>
  rescaleCharts(
    cfgs.map((cfg, i) => ({
      target: { slideId: `s${i}`, shapeId: `a${i}`, left: 0, top: 0 },
      cfg,
      extent: valueExtent(cfg)!,
    })),
  ).rescaled.map((r) => r.cfg.scale?.min);

describe("Same scale's shared minimum", () => {
  const cases: [string, ChartConfig[], number][] = [
    ["a negative set minimum", [chart([66, 12, 65, -45]), chart([-7, -54, -18, -45], -10)], -100],
    [
      "a set minimum over zero beside a box plot",
      [chart([5, 90, 95], 50), chart([30, 40, 50, 60], undefined, "boxplot")],
      0,
    ],
    ["a log set foot", [chart([1, 50, 900], 100, "line", true), chart([20, 500], undefined, "line", true)], 0.1],
  ];
  it.each(cases)("shows every number on the first press, with %s", (_, cfgs, floor) => {
    const first = scalesAfter(cfgs);
    expect(first).toEqual([floor, floor]);
    expect(scalesAfter(cfgs)).toEqual(first);
  });
});

describe("a callout's tail and the growth caption", () => {
  it("moves the bubble so that the tail does not strike the caption", () => {
    const nodes = buildChart({
      kind: "stacked",
      width: 720,
      height: 240,
      data: {
        categories: ["APAC", "West", "Online"],
        series: [
          { name: "Enterprise", values: [21, 39, 20] },
          { name: "SMB", values: [80, 43, 64] },
          { name: "Consumer", values: [40, 73, 44] },
        ],
      },
      decorations: { callouts: [{ text: "Price change", category: 1 }], cagr: { from: 0, to: 2 } },
    }).nodes;
    const tail = nodes.find((n) => n.name === "callout-tail-0") as { x1: number; y1: number; x2: number; y2: number };
    const caption = nodes.find((n) => n.name === "cagr-label") as { x: number; y: number; w: number; h: number };
    const hits = Array.from({ length: 101 }, (_, k) => ({
      x: tail.x1 + ((tail.x2 - tail.x1) * k) / 100,
      y: tail.y1 + ((tail.y2 - tail.y1) * k) / 100,
    })).filter(
      (p) =>
        p.x > caption.x + caption.w * 0.3 &&
        p.x < caption.x + caption.w * 0.7 &&
        p.y > caption.y &&
        p.y < caption.y + caption.h,
    );
    expect(hits).toEqual([]);
  });
});

describe("a combo with a set axis minimum", () => {
  it("counts the room for the line's number from the minimum", () => {
    const axis = buildChart({
      kind: "combo",
      width: 480,
      height: 300,
      scale: { min: 900 },
      decorations: { valueAxis: true, segmentLabels: true },
      data: {
        categories: ["a", "b", "c"],
        series: [
          { name: "Cols", values: [950, 980, 1010] },
          { name: "L", type: "line", values: [900, 1200, 1000] },
        ],
      },
    })
      .nodes.filter((n) => n.name === "value-axis")
      .map((n) => Number((n as { text: string }).text.replace(/,/g, "")));
    expect(Math.max(...axis)).toBeLessThanOrEqual(1300);
  });
});
