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
const chart = (
  kind: ChartKind,
  n: number,
  unit: string,
  large: boolean,
  valueAxis: boolean,
  max?: number,
): ChartConfig => {
  const falling = Array.from({ length: n }, (_, i) => 100 - i * 5);
  const series: ChartConfig["data"]["series"] = [{ name: "Omsætning", values: falling }];
  if (kind === "combo") series.push({ name: "Mål", type: "line", values: falling.map((v) => v + 4) });
  if (kind === "stacked100") series.push({ name: "Rest", values: falling.map((v) => 200 - v) });
  return {
    kind,
    ...(large ? { width: 900, height: 500 } : { width: 480, height: 300 }),
    valueAxisTitle: unit,
    ...(max ? { scale: { max } } : {}),
    data: { categories: falling.map((_, i) => `${2015 + i}`), series },
    decorations: { totals: true, segmentLabels: true, valueAxis, cagr: { from: 0, to: n - 1 } },
  };
};

describe.each(KINDS)("the growth arrow of a falling %s", (kind) => {
  for (const unit of ["mio. kr.", "Omsætning, mio. kr.", "Omsætning\nmio. kr."])
    for (const n of [5, 8, 12])
      for (const large of [false, true])
        it.each([
          [true, undefined],
          [false, undefined],
          [true, 100],
          [true, 120],
          [false, 100],
        ])(`${n} categories, ${JSON.stringify(unit)}${large ? ", large" : ""}, axis %s, maximum %s`, (axis, max) => {
          const { nodes } = buildChart(chart(kind, n, unit, large, axis, max));
          const arrow = nodes.find((x) => x.name === "cagr-line");
          const said = nodes.find((x) => x.name === "value-axis-title");
          if (arrow?.kind !== "line" || said?.kind !== "text") throw new Error("no arrow, or no unit");
          const ink = inkOf(said);
          const box = { x: ink.x0, y: ink.y0, w: ink.x1 - ink.x0, h: ink.y1 - ink.y0 };
          expect(segmentHitsBox(arrow.x1, arrow.y1, arrow.x2, arrow.y2, box)).toBe(false);
          expect(Math.min(arrow.y1, arrow.y2)).toBeGreaterThanOrEqual(0);
        });
});

/** The unit's foot became the ceiling of the whole arrow, over a tall column between its ends too: the arrow struck that one's number. */
describe("an arrow whose tallest column stands between its ends, on a maximum of that column", () => {
  const categories = ["2020", "2021", "2022", "2023", "2024"];
  const data = { categories, series: [{ name: "North", values: [20, 45, 80, 50, 60] }] };
  for (const kind of ["stacked", "clustered", "line", "combo"] as const)
    for (const unit of ["DKK m", "DKK m\nfixed"])
      it(`${kind}, ${JSON.stringify(unit)}`, () => {
        const struck: string[] = [];
        for (const width of [250, 360, 480, 700])
          for (let height = 180; height <= 420; height += 8) {
            const { nodes } = buildChart({
              kind,
              width,
              height,
              title: "Revenue",
              valueAxisTitle: unit,
              scale: { max: 80 },
              data,
              decorations: { cagr: { from: 0, to: 4 }, totals: true },
            });
            const arrow = nodes.find((x) => x.name === "cagr-line");
            if (arrow?.kind !== "line") continue;
            for (const n of nodes) {
              if (n.kind !== "text" || n.text !== "80") continue;
              const ink = inkOf(n);
              const box = { x: ink.x0, y: ink.y0, w: ink.x1 - ink.x0, h: ink.y1 - ink.y0 };
              if (segmentHitsBox(arrow.x1, arrow.y1, arrow.x2, arrow.y2, box)) struck.push(`${width} x ${height}`);
            }
          }
        expect(struck).toEqual([]);
      });
});

/** A wide unit stands over both ends of an arrow between neighbours, and the arrow asked once for the room it needs. */
describe("an arrow between two neighbours, under a wide unit", () => {
  const VALUES = { rising: [10, 14, 19, 27, 40], falling: [40, 27, 19, 14, 10], flat: [20, 21, 20, 21, 22] };
  const SIZES = [
    [320, 200],
    [400, 250],
    [480, 200],
    [480, 300],
  ];
  for (const [name, values] of Object.entries(VALUES))
    for (const [width, height] of SIZES)
      for (const unit of ["DKK million, constant 2021 prices", "DKK million\nconstant prices"])
        it.each(["stacked", "line", "waterfall"] as const)(
          `${name}, ${width} x ${height}, ${JSON.stringify(unit)}, %s`,
          (kind) => {
            const { nodes } = buildChart({
              kind,
              width,
              height,
              valueAxisTitle: unit,
              data: { categories: values.map((_, i) => `${2021 + i}`), series: [{ name: "Revenue", values }] },
              decorations: { cagr: { from: 0, to: 1 } },
            });
            const arrow = nodes.find((x) => x.name === "cagr-line");
            const said = nodes.find((x) => x.name === "value-axis-title");
            // A chart too low for the unit leaves it out.
            if (said?.kind !== "text" || arrow?.kind !== "line") return;
            const ink = inkOf(said);
            const box = { x: ink.x0, y: ink.y0, w: ink.x1 - ink.x0, h: ink.y1 - ink.y0 };
            expect(segmentHitsBox(arrow.x1, arrow.y1, arrow.x2, arrow.y2, box)).toBe(false);
          },
        );
});
