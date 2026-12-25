import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { LineNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import { inkOf } from "./helpers/label-ink";

/**
 * A band's name was kept clear of the arrows and the columns but not of the data's own lines: on a line chart
 * "Price increase period" was drawn through the first series. A line counts as a mark like a column does: the name
 * takes the first place clear of it, and where none is clear it goes in front on a plate rather than being left out.
 */
const P = ["P1", "P2", "P3", "P4", "P5", "P6", "P7", "P8", "P9"];
const line = (extra: Partial<ChartConfig> = {}, bands: NonNullable<ChartConfig["decorations"]>["bands"] = []) =>
  ({
    kind: "line",
    width: 640,
    height: 360,
    data: {
      categories: P,
      series: [
        { name: "S0", values: [82, 87, 84, 89, 94, 97, 93, 97, 100] },
        { name: "S1", values: [75, 74, 78, 77, 73, 70, 68, 64, 69] },
      ],
    },
    decorations: { bands },
    ...extra,
  }) as ChartConfig;

/** The data's lines the name must not be drawn through. */
const dataLines = (cfg: ChartConfig) =>
  buildChart(cfg).nodes.filter((n): n is LineNode => n.kind === "line" && /^line-\d+-\d+/.test(n.name ?? ""));

/** Whether a segment crosses the box, by sampling it (the box is small, the segments are long and shallow). */
const crosses = (l: LineNode, b: { x0: number; y0: number; x1: number; y1: number }) => {
  for (let i = 0; i <= 400; i++) {
    const t = i / 400;
    const x = l.x1 + (l.x2 - l.x1) * t;
    const y = l.y1 + (l.y2 - l.y1) * t;
    if (x > b.x0 && x < b.x1 && y > b.y0 && y < b.y1) return true;
  }
  return false;
};

describe("a band's name and the data's lines", () => {
  it("is not drawn through a line chart's series", () => {
    const cfg = line({}, [{ axis: "x", from: 6, to: 8, label: "Price increase period" }]);
    const name = buildChart(cfg).nodes.find((n) => n.name === "band-label-0") as TextNode;
    expect(name).toBeDefined();
    const ink = inkOf(name);
    expect(dataLines(cfg).filter((l) => crosses(l, ink))).toEqual([]);
  });

  it("is not drawn through the series of a line chart with a title either", () => {
    const cfg = line({ title: "Price" }, [{ axis: "x", from: 6, to: 8, label: "Price increase period" }]);
    const ink = inkOf(buildChart(cfg).nodes.find((n) => n.name === "band-label-0") as TextNode);
    expect(dataLines(cfg).filter((l) => crosses(l, ink))).toEqual([]);
  });

  it("stays, whole, where lines cross every place in its band", () => {
    const zig = [10, 90, 20, 80, 30, 70, 40, 60, 50];
    const cfg = line(
      {
        height: 120,
        data: {
          categories: P,
          series: [0, 1, 2, 3, 4, 5].map((k) => ({ name: `S${k}`, values: zig.map((v) => v + k * 3) })),
        },
      },
      [{ axis: "x", from: 0, to: 1, label: "Launch" }],
    );
    const name = buildChart(cfg).nodes.find((n) => n.name === "band-label-0") as TextNode | undefined;
    expect(name).toBeDefined();
    expect(name!.text).toBe("Launch");
  });

  it("keeps the place of a name no line crosses", () => {
    const cfg = line({}, [{ axis: "x", from: 0, to: 1, label: "Launch" }]);
    const scene = buildChart(cfg);
    const stripe = scene.nodes.find((n) => n.name === "band-0") as { x: number };
    const name = scene.nodes.find((n) => n.name === "band-label-0") as TextNode;
    expect(name.x).toBe(stripe.x + 3);
  });
});
