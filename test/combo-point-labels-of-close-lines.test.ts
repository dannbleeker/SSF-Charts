import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { tightBox } from "../src/core/collide";
import type { TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import { overlappingPairs } from "./helpers/label-ink";

/**
 * Upright, the numbers of close lines on a combo hung over their own points and were printed through each other
 * (39/36, 53/50 on ten close lines) or dropped where a total stood on them. They go through the same
 * `separatePointLabels` pass a line chart uses; one that cannot be placed clear is left out.
 */
const tenLines = (fontSize: number): ChartConfig => {
  const c = sampleConfig("combo") as ChartConfig;
  return {
    ...c,
    width: 480,
    height: 300,
    secondaryAxis: true,
    style: { fontSize },
    data: {
      ...c.data,
      series: Array.from({ length: 10 }, (_, i) => ({
        ...c.data.series[i % 3],
        name: `Series ${i + 1}`,
        values: c.data.series[i % 3].values.map((v) => (v == null ? v : v + i)),
      })),
    },
  } as ChartConfig;
};

describe("a combo's point labels of close lines", () => {
  it("no number is drawn through another, at either size", () => {
    for (const fs of [10, 18]) {
      const scene = buildChart(tenLines(fs));
      const pairs = overlappingPairs(scene, (a, b) => a.startsWith("combo-label-") && b.startsWith("combo-label-"));
      expect(pairs, `font ${fs}`).toEqual([]);
    }
  });

  it("the numbers that can be placed clear stay (a pass that dropped them all would also pass the first test)", () => {
    const count = (fs: number) =>
      buildChart(tenLines(fs)).nodes.filter((n) => n.kind === "text" && (n.name ?? "").startsWith("combo-label-"))
        .length;
    expect(count(10)).toBeGreaterThanOrEqual(8);
    expect(count(18)).toBeGreaterThanOrEqual(2);
  });

  it("a number moved under its point clears the columns' own labels, and one with no clear spot stays where it hung", () => {
    // Two stacked columns and two lines at 18 pt: "440" at C5 went under its point, onto a column's label, and was dropped.
    const cfg = {
      kind: "combo",
      secondaryAxis: false,
      horizontal: false,
      decorations: { totals: false, labels: true },
      data: {
        categories: ["C1", "C2", "C3", "C4", "C5", "C6", "C7"],
        series: [
          { name: "Col0", values: [346, 538, 600, 277, 689, 626, 468] },
          { name: "Col1", values: [280, 667, 329, 485, 465, 442, 353] },
          { name: "Line0", type: "line", values: [623.1, 432, 575.8, 460.2, 496.7, 552.1, 555.4] },
          { name: "Line1", type: "line", values: [497.4, 566.3, 472.8, 544.7, 440.2, 449.9, 559.7] },
        ],
      },
      width: 480,
      height: 300,
      style: { fontSize: 18 },
    } as ChartConfig;
    const scene = buildChart(cfg);
    const label = scene.nodes.find((n) => n.name === "combo-label-1-4") as { text: string } | undefined;
    expect(label?.text).toBe("440");
  });
});

describe("numbers stacked over a category", () => {
  it("stand in the order of their lines when the lower line's has no room under its point", () => {
    // C1: Line0 623 over Line1 497, whose spots below are taken by the column's 280. 497 was put above 623 and read as Line0's.
    const scene = buildChart({
      kind: "combo",
      width: 480,
      height: 300,
      style: { fontSize: 18 },
      decorations: { totals: false, labels: true },
      data: {
        categories: ["C1", "C2", "C3", "C4", "C5", "C6", "C7"],
        series: [
          { name: "Col0", values: [346, 538, 600, 277, 689, 626, 468] },
          { name: "Col1", values: [280, 667, 329, 485, 465, 442, 353] },
          { name: "Line0", type: "line", values: [623.1, 432, 575.8, 460.2, 496.7, 552.1, 555.4] },
          { name: "Line1", type: "line", values: [497.4, 566.3, 472.8, 544.7, 440.2, 449.9, 559.7] },
        ],
      },
    } as unknown as ChartConfig);
    const at = (text: string) => {
      const n = scene.nodes.find(
        (m) => m.kind === "text" && m.text === text && /^combo-label-.*-0$/.test(m.name ?? ""),
      );
      return n && tightBox(n as TextNode).y;
    };
    expect(at("623")).toBeDefined();
    expect(at("497")).toBeDefined();
    expect(at("623")!).toBeLessThan(at("497")!);
  });
});
