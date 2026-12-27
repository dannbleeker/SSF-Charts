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
