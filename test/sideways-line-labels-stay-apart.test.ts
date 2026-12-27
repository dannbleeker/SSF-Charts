import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { RectNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import { inkOf, overlappingPairs } from "./helpers/label-ink";

/** A sideways line chart's numbers stand beside their marks in one row per category, so close values ran together ("7076", "84" under "90"). */
describe("the value labels of a sideways line chart", () => {
  const lines = (width: number, height: number, fontSize: number): ChartConfig =>
    ({
      kind: "line",
      horizontal: true,
      width,
      height,
      style: { fontSize },
      title: "Revenue by business line",
      valueAxisTitle: "Revenue (EUR million)",
      data: {
        categories: ["Q1", "Q2", "Q3", "Q4"],
        series: [
          { name: "Enterprise Software Licences", values: [120, 132, 144, 156] },
          { name: "Professional Services & Consulting", values: [60, 68, 76, 84] },
          { name: "Managed Cloud Hosting", values: [30, 50, 70, 90] },
          { name: "Hardware Maintenance", values: [40, 37, 34, 31] },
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

  it.each(sizes)("keep off one another and off other lines' marks: %ix%i at %ipt", (w, h, fs) => {
    const scene = buildChart(lines(w, h, fs));
    const labels = scene.nodes.filter((n): n is TextNode => n.kind === "text" && /^label-/.test(n.name ?? ""));
    expect(labels).toHaveLength(16);
    expect(overlappingPairs(scene, (a, b) => /^label-/.test(a) && /^label-/.test(b))).toEqual([]);
    const marks = scene.nodes.filter((n): n is RectNode => n.kind === "rect" && /^marker-/.test(n.name ?? ""));
    for (const l of labels) {
      const [, si, c] = l.name!.split("-");
      const ink = inkOf(l);
      const own = marks.find((m) => m.name === `marker-${si}-${c}`)!;
      const row = marks.filter((m) => m.name!.endsWith(`-${c}`));
      for (const m of row) {
        const onIt = ink.x0 < m.x + m.w && ink.x1 > m.x && ink.y0 < m.y + m.h && ink.y1 > m.y;
        expect(onIt, `${l.name} "${l.text}" on ${m.name}`).toBe(false);
      }
      // Still reads as its own: no other line's mark stands between the number and its point.
      const mid = (r: RectNode) => r.x + r.w / 2;
      const lo = Math.min(mid(own), (ink.x0 + ink.x1) / 2);
      const hi = Math.max(mid(own), (ink.x0 + ink.x1) / 2);
      expect(
        row.filter((m) => m !== own && mid(m) > lo && mid(m) < hi).map((m) => m.name),
        `${l.name} "${l.text}"`,
      ).toEqual([]);
    }
  });
});

/** Both arms of the line go right from a low point, through a number beside it. */
it("a sideways line's number at a low point stands left of it", () => {
  const { nodes } = buildChart({
    kind: "line",
    horizontal: true,
    width: 480,
    height: 240,
    data: { categories: ["North", "Centre", "South"], series: [{ name: "Score", values: [5, 2, 5] }] },
  } as unknown as ChartConfig);
  const side = (c: number) => {
    const ink = inkOf(nodes.find((n) => n.name === `label-0-${c}`) as TextNode);
    const mark = nodes.find((n) => n.name === `marker-0-${c}`) as RectNode;
    return ink.x1 <= mark.x ? "left" : "right";
  };
  expect([0, 1, 2].map(side)).toEqual(["right", "left", "right"]);
});

it("numbers moved side by side keep a gap, and none stands on its own mark", () => {
  const { nodes } = buildChart({
    kind: "line",
    horizontal: true,
    width: 420,
    height: 380,
    data: {
      categories: ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat"],
      series: [
        { name: "A", values: [20, 21, 22, 23, 24, 25] },
        { name: "B", values: [20, 22, 19, 21, 20, 22] },
        { name: "C", values: [21, 20, 22, 19, 23, 18] },
      ],
    },
    decorations: { seriesLabels: true, valueAxis: true, categoryAxis: true, segmentLabels: true },
  } as unknown as ChartConfig);
  const labels = nodes.filter((n): n is TextNode => n.kind === "text" && /^label-/.test(n.name ?? ""));
  expect(labels.length).toBeGreaterThan(14);
  for (const l of labels) {
    const ink = inkOf(l);
    const mark = nodes.find((n) => n.name === l.name!.replace("label", "marker")) as RectNode;
    const beside = ink.x1 <= mark.x || ink.x0 >= mark.x + mark.w;
    expect(beside || ink.y1 <= mark.y || ink.y0 >= mark.y + mark.h, l.name).toBe(true);
    for (const o of labels.map(inkOf))
      if (Math.abs(o.y0 - ink.y0) < 2 && o.x0 > ink.x0) expect(o.x0 - ink.x1, l.name).toBeGreaterThan(1);
  }
});

it("a number its line would strike on both sides stands a little higher or lower", () => {
  const { nodes } = buildChart({
    kind: "line",
    horizontal: true,
    width: 400,
    height: 260,
    data: {
      categories: ["Jan", "Feb", "Mar", "Apr", "May"],
      series: [{ name: "Score", values: [10, 40, 100, 30, 60] }],
    },
  } as unknown as ChartConfig);
  const labels = nodes.filter((n): n is TextNode => n.kind === "text" && /^label-/.test(n.name ?? ""));
  expect(labels.map((l) => l.text)).toEqual(["10", "40", "100", "30", "60"]);
  const lines = nodes.flatMap((n) => (n.kind === "line" && /^line-/.test(n.name ?? "") ? [n] : []));
  for (const l of labels) {
    const ink = inkOf(l);
    for (const n of lines)
      for (let t = 0; t <= 1; t += 0.005) {
        const [x, y] = [n.x1 + (n.x2 - n.x1) * t, n.y1 + (n.y2 - n.y1) * t];
        const on = x > ink.x0 + 1 && x < ink.x1 - 1 && y > ink.y0 + 1 && y < ink.y1 - 1;
        expect(on, `${l.text} is struck by its line`).toBe(false);
      }
  }
});

it.each(["waterfall", "clustered", "mekko"])(
  "a sideways combo's close lines: numbers and names stay apart (%s)",
  (columns) => {
    const bars = columns === "waterfall" ? [30, -10, 20, 40] : [30, 10, 20, 40];
    const { nodes } = buildChart({
      kind: "combo",
      horizontal: true,
      combo: { columns },
      width: 420,
      height: 300,
      data: {
        categories: ["Q1", "Q2", "Q3", "Q4"],
        series: [
          { name: "Bars", values: bars },
          { name: "Average selling price per unit", type: "line", values: [36, 41, 33, 47] },
          { name: "Margin", type: "line", values: [31, 38, 33, 45] },
        ],
      },
      decorations: { seriesLabels: true },
    } as unknown as ChartConfig);
    const texts = nodes.filter((n): n is TextNode => n.kind === "text" && /^combo-(series-)?label-/.test(n.name ?? ""));
    const marks = nodes.filter((n): n is RectNode => n.kind === "rect" && /^combo-marker-/.test(n.name ?? ""));
    expect(texts.length).toBeGreaterThan(6);
    for (const [i, t] of texts.entries()) {
      const a = inkOf(t);
      const meets = (x0: number, y0: number, x1: number, y1: number) =>
        a.x0 < x1 && a.x1 > x0 && a.y0 < y1 && a.y1 > y0;
      for (const m of marks) expect(meets(m.x, m.y, m.x + m.w, m.y + m.h), `${t.text} on ${m.name}`).toBe(false);
      for (const o of texts.slice(i + 1).map(inkOf)) expect(meets(o.x0, o.y0, o.x1, o.y1), t.text).toBe(false);
    }
  },
);
