import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

/**
 * On a clustered chart the error bar takes the tallest bar's value, and stood at the middle of the cluster: between two bars,
 * or over a shorter one. It stands on the bar it measures, upright and sideways.
 */
const cfg = (horizontal: boolean, clustered = true): ChartConfig =>
  ({
    kind: clustered ? "clustered" : "stacked",
    width: 560,
    height: 340,
    horizontal,
    data: {
      categories: ["Q1", "Q2"],
      series: [
        { name: "A", values: [30, 60] },
        { name: "B", values: [50, 20] },
        { name: "Error", values: [5, 5] },
      ],
    },
  }) as ChartConfig;

const at = (c: ChartConfig, name: string) => buildChart(c).nodes.find((n) => n.name === name);
const crossOf = (c: ChartConfig, name: string) => {
  const n = at(c, name);
  if (n?.kind === "line") return c.horizontal ? n.y1 : n.x1;
  if (n?.kind === "rect") return c.horizontal ? n.y + n.h / 2 : n.x + n.w / 2;
  throw new Error("no " + name);
};

describe("an error bar on a clustered chart", () => {
  it.each([false, true])("stands on the tallest bar of its cluster (horizontal: %s)", (h) => {
    expect(crossOf(cfg(h), "error-0")).toBeCloseTo(crossOf(cfg(h), "seg-1-0"), 1);
    expect(crossOf(cfg(h), "error-1")).toBeCloseTo(crossOf(cfg(h), "seg-0-1"), 1);
  });
  it("still stands on the middle of a stacked column", () => {
    expect(crossOf(cfg(false, false), "error-0")).toBeCloseTo(crossOf(cfg(false, false), "seg-0-0"), 1);
  });
});
