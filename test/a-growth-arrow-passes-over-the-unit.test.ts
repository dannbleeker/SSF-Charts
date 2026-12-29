import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { segmentHitsBox } from "../src/core/collide";
import type { ChartConfig, ChartKind } from "../src/core/types";
import { inkOf } from "./helpers/label-ink";

/**
 * On a falling series the growth arrow starts over the first column, where the unit of the axis stands, and it struck the unit through:
 * the arrow has a list of what it passes over, and the unit was not on it.
 */
const KINDS: ChartKind[] = ["stacked", "clustered", "stacked100", "line", "area", "combo", "waterfall"];
const chart = (kind: ChartKind, n: number, unit: string, large: boolean, valueAxis: boolean): ChartConfig => {
  const falling = Array.from({ length: n }, (_, i) => 100 - i * 5);
  const series: ChartConfig["data"]["series"] = [{ name: "Omsætning", values: falling }];
  if (kind === "combo") series.push({ name: "Mål", type: "line", values: falling.map((v) => v + 4) });
  if (kind === "stacked100") series.push({ name: "Rest", values: falling.map((v) => 200 - v) });
  return {
    kind,
    ...(large ? { width: 900, height: 500 } : { width: 480, height: 300 }),
    valueAxisTitle: unit,
    data: { categories: falling.map((_, i) => `${2015 + i}`), series },
    decorations: { totals: true, segmentLabels: true, valueAxis, cagr: { from: 0, to: n - 1 } },
  };
};

describe.each(KINDS)("the growth arrow of a falling %s", (kind) => {
  for (const unit of ["mio. kr.", "Omsætning, mio. kr.", "Omsætning\nmio. kr."])
    for (const n of [5, 8, 12])
      for (const large of [false, true])
        it.each([true, false])(`${n} categories, ${JSON.stringify(unit)}${large ? ", large" : ""}, axis %s`, (axis) => {
          const { nodes } = buildChart(chart(kind, n, unit, large, axis));
          const arrow = nodes.find((x) => x.name === "cagr-line");
          const said = nodes.find((x) => x.name === "value-axis-title");
          if (arrow?.kind !== "line" || said?.kind !== "text") throw new Error("no arrow, or no unit");
          const ink = inkOf(said);
          const box = { x: ink.x0, y: ink.y0, w: ink.x1 - ink.x0, h: ink.y1 - ink.y0 };
          expect(segmentHitsBox(arrow.x1, arrow.y1, arrow.x2, arrow.y2, box)).toBe(false);
          expect(Math.min(arrow.y1, arrow.y2)).toBeGreaterThanOrEqual(0);
        });
});
