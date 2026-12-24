import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

/**
 * On a sideways range chart the total stands past the labels of the dots, and
 * the room for them (`dotLabelReach`) was added also when every dot hangs left
 * of the baseline: the total stood 40 pt from the axis with no label there. Only
 * what a label spills over the baseline counts.
 */

const range = (a: number[], b: number[], labels: boolean): ChartConfig =>
  ({
    kind: "clustered",
    width: 560,
    height: 300,
    horizontal: true,
    data: {
      categories: ["North", "South", "East"],
      series: [
        { name: "Before", values: a },
        { name: "After", values: b },
      ],
    },
    decorations: { barStyle: "range", totals: true, segmentLabels: labels },
  }) as ChartConfig;

const totalX = (cfg: ChartConfig, c: number) => {
  const t = buildChart(cfg).nodes.find((n) => n.kind === "text" && n.name === `total-${c}`);
  if (t?.kind !== "text") throw new Error("no total");
  return t.x;
};

describe("a sideways range total over negative dots", () => {
  it("all negative, labels clear of the baseline: the total is where it is with no labels at all", () => {
    const a = [-40, -25, -30];
    const b = [-22, -35, -15];
    for (let c = 0; c < 3; c++) expect(totalX(range(a, b, true), c)).toBeCloseTo(totalX(range(a, b, false), c), 1);
  });

  it("a label that spills over the baseline still pushes the total past it", () => {
    const a = [-40, -25, -30];
    const b = [-22, -35, -0.4];
    expect(totalX(range(a, b, true), 2)).toBeGreaterThan(totalX(range(a, b, false), 2) + 5);
  });

  it("positive and mixed ranges keep the room past their labels", () => {
    const a = [40, 25, 30];
    const b = [22, 35, 5];
    for (let c = 0; c < 3; c++)
      expect(totalX(range(a, b, true), c)).toBeGreaterThan(totalX(range(a, b, false), c) + 10);
    const m = [-10, 25, 30];
    expect(totalX(range(m, b, true), 1)).toBeGreaterThan(totalX(range(m, b, false), 1) + 10);
  });
});
