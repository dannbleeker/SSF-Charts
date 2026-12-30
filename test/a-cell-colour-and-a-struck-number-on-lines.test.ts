/**
 * A cell's colour on a line or combo point is measured as it is drawn (bold), written only where it can be read, and a
 * callout's tail keeps off a number standing over its column.
 */
import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { valueExtent } from "../src/core/chart";

type Node = { name?: string; text?: string; color?: string; bold?: boolean; [k: string]: unknown };
const nodes = (cfg: unknown) => buildChart(cfg as ChartConfig).nodes as unknown as Node[];
const named = (cfg: unknown, name: string) => nodes(cfg).find((n) => n.name === name) as Node;

const combo = (line: object, extra: object = {}) => ({
  kind: "combo",
  width: 480,
  height: 300,
  data: {
    categories: ["a", "b", "c", "d"],
    series: [
      { name: "A", values: [72, 59, 40, 24] },
      { name: "B", values: [97, 89, 63, 33] },
      { name: "L", values: [17, 12, 82, 65], type: "line", ...line },
    ],
  },
  decorations: { segmentLabels: true },
  ...extra,
});

describe("a callout's tail", () => {
  it("does not run through a combo line's number", () => {
    const cfg = combo({}, { decorations: { segmentLabels: true, callouts: [{ text: "Launch", category: 3 }] } });
    const number = named(cfg, "combo-label-0-3") as unknown as { x: number; y: number; w: number; h: number };
    const tail = named(cfg, "callout-tail-0") as unknown as { x1: number; y1: number; x2: number; y2: number };
    const cx = number.x + number.w / 2;
    const at = (number.y + number.h / 2 - tail.y1) / (tail.y2 - tail.y1);
    const x = tail.x1 + at * (tail.x2 - tail.x1);
    expect(at < 0 || at > 1 || Math.abs(x - cx) > 8).toBe(true);
  });
});

describe("a cell colour on a point", () => {
  it("keeps every name and number the uncoloured chart prints", () => {
    const series = (colors?: string[]) => ({
      kind: "combo",
      width: 498,
      height: 328,
      horizontal: true,
      data: {
        categories: ["c1", "c2", "c3", "c4", "c5", "c6", "c7", "c8"],
        series: [
          { name: "A", values: [55458, 78234, 27204, 19702, 23547, 33827, 30544, 53140] },
          { name: "M", values: [50376, 60716, 35322, 7937, 80614, 61573, 83451, 7926], type: "marker", colors },
        ],
      },
      decorations: { segmentLabels: true },
    });
    const texts = (cfg: unknown) =>
      nodes(cfg)
        .filter((n) => /^combo-(series-)?label/.test(n.name ?? ""))
        .map((n) => n.text);
    expect(texts(series(Array(8).fill("#c00000")))).toEqual(texts(series()));
  });

  it("writes its number in the chart's ink where the colour would not be read", () => {
    for (const kind of ["combo", "line"]) {
      const cfg =
        kind === "combo"
          ? combo({ colors: ["#ffff99"] })
          : {
              kind,
              width: 480,
              height: 300,
              data: { categories: ["a", "b"], series: [{ name: "S", values: [3, 5], colors: ["#ffff99"] }] },
            };
      const name = kind === "combo" ? "combo-label-0-0" : "label-0-0";
      expect(named(cfg, name).color, kind).not.toBe("#ffff99");
    }
  });

  it("is written in it on a horizontal line chart too", () => {
    const cfg = {
      kind: "line",
      horizontal: true,
      width: 480,
      height: 300,
      data: { categories: ["a", "b"], series: [{ name: "S", values: [3, 5], colors: ["#c00000"] }] },
    };
    // Not bold: sideways the wider writing cost numbers their places.
    expect(named(cfg, "label-0-0")).toMatchObject({ color: "#c00000" });
  });
});

describe("the range a combo gives Same scale", () => {
  it("is the data's, whatever minimum is stored", () => {
    const own = combo({ values: [50, 70, 100] });
    for (const min of [-400, 200, 500])
      expect(valueExtent({ ...own, scale: { min } } as ChartConfig), String(min)).toEqual(
        valueExtent(own as ChartConfig),
      );
  });
});
