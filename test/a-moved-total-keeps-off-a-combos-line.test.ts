import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { LineNode, RectNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import { inkOf } from "./helpers/label-ink";

/** A combo whose first total lands on the cut, right under the marker of the line's own point. */
const combo = (returns: number[]): ChartConfig => ({
  kind: "combo",
  width: 480,
  height: 300,
  title: "Sales and margin",
  data: {
    categories: ["Jan", "Feb", "Mar", "Apr", "May"],
    series: [
      { name: "Online", values: [30, 41, 88, 34, 35] },
      { name: "Stores", values: [68, 73, 22, 11, 74] },
      { name: "Returns", type: "line", values: returns },
    ],
  },
  decorations: { totals: true, segmentLabels: false, valueAxis: true },
  axisBreak: { from: 100, to: 450 },
});

/** The totals that stand on a marker, or that a piece of a line runs through. */
function covered(cfg: ChartConfig): string[] {
  const { nodes } = buildChart(cfg);
  const totals = nodes.filter((n): n is TextNode => n.kind === "text" && /^total-/.test(n.name ?? "") && !!n.text);
  const markers = nodes.filter((n): n is RectNode => n.kind === "rect" && /^combo-marker-/.test(n.name ?? ""));
  const lines = nodes.filter((n): n is LineNode => n.kind === "line" && /^combo-line-/.test(n.name ?? ""));
  expect(totals.length * markers.length * lines.length).toBeGreaterThan(0);
  return totals
    .filter((t) => {
      const b = inkOf(t);
      const onMarker = markers.some((m) => m.x < b.x1 && m.x + m.w > b.x0 && m.y < b.y1 - 2 && m.y + m.h > b.y0 + 2);
      const crossed = lines.some((l) => {
        const from = Math.max(l.x1, b.x0);
        const to = Math.min(l.x2, b.x1);
        const at = (x: number) => l.y1 + ((l.y2 - l.y1) * (x - l.x1)) / (l.x2 - l.x1);
        return from < to && Math.max(at(from), at(to)) > b.y0 + 2 && Math.min(at(from), at(to)) < b.y1 - 2;
      });
      return onMarker || crossed;
    })
    .map((t) => t.name!);
}

it("a total moved off the axis break does not land on the line of a combo, or on its marker", () => {
  expect(covered(combo([257, 504, 66, 29, 41]))).toEqual([]);
});

it("a point's number stays on its point's side of the cut, and out of the bars of other series", () => {
  const cases = [
    {
      cfg: { width: 640, height: 360, axisBreak: { from: 150, to: 350 } },
      categories: ["FY0", "Q1", "FY2", "North3", "North4"],
      bars: [
        [12, 114, 87, 78, 700],
        [16, 43, 10, 843, 752],
        [416, 77, 38, 860, 108],
      ],
      line: [87, 16, 9, 23, 21],
    },
    {
      cfg: { width: 320, height: 300, axisBreak: { from: 60, to: 260 } },
      categories: ["North0", "FY1", "Jan2"],
      bars: [[39, 65, 875]],
      line: [798, 82, 38],
    },
  ];
  for (const { cfg, categories, bars, line } of cases) {
    const { nodes } = buildChart({
      kind: "combo",
      ...cfg,
      data: {
        categories,
        series: [...bars.map((values, i) => ({ name: `S${i}`, values })), { name: "L", type: "line", values: line }],
      },
      decorations: { totals: true },
    });
    const band = nodes.find((n) => n.name === "axis-break");
    if (band?.kind !== "rect") throw new Error("no break");
    let seen = 0;
    for (const t of nodes) {
      const at = t.kind === "text" && t.text ? /^combo-label-(.*)$/.exec(t.name ?? "") : null;
      if (!at || t.kind !== "text") continue;
      const marker = nodes.find((n) => n.name === `combo-marker-${at[1]}`);
      if (marker?.kind !== "rect") throw new Error(`no marker for ${t.text}`);
      if (marker.y <= band.y + band.h) continue;
      seen++;
      const ink = inkOf(t);
      expect((ink.y0 + ink.y1) / 2, t.text).toBeGreaterThan(band.y);
    }
    expect(seen).toBeGreaterThan(0);
  }
});
