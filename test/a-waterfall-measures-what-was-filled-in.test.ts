import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import type { RectNode, TextNode } from "../src/core/scene";

const waterfall = (categories: string[], values: (number | null)[], extra: Partial<ChartConfig> = {}): ChartConfig => ({
  kind: "waterfall",
  width: 640,
  height: 360,
  data: { categories, series: [{ name: "S", values }] },
  ...extra,
});
const mean = (cfg: ChartConfig) =>
  buildChart({ ...cfg, decorations: { valueLines: [{ mode: "mean" }] } }).nodes.find(
    (n): n is TextNode => n.kind === "text" && /Ø/.test(n.text),
  )!.text;

describe("a waterfall's mean and its 'of which' parts", () => {
  it("leaves an empty step out of the mean, after the bridge and before it", () => {
    const year = waterfall(["Start", "Jan", "Feb"], [100, 20, 30]);
    expect(mean(waterfall(["Start", "Jan", "Feb", "Mar", "Apr"], [100, 20, 30, null, null]))).toBe(mean(year));
    expect(mean(waterfall(["", "Start", "Jan", "Feb"], [null, 100, 20, 30]))).toBe(mean(year));
  });

  it("stands a part after a gap on the part before the gap", () => {
    const cfg = waterfall(["Start", "Sales", "P1", "", "P2", "End"], [100, 50, 30, null, 20, null], {
      waterfall: { totalIndices: [5], spacerIndices: [3], detailGroups: [{ of: 1, indices: [2, 3, 4] }] },
    });
    const bar = (c: number) =>
      buildChart(cfg).nodes.find((n): n is RectNode => n.kind === "rect" && n.name === `bar-${c}`)!;
    expect(bar(4).y + bar(4).h).toBeCloseTo(bar(2).y, 1);
  });
});
