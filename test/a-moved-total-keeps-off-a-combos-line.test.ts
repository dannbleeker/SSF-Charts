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
