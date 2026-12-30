import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

// An axis with one end set rounds the other from it, as `valueScale` does: an Error row, a Target row, a value line,
// small multiples or a combo's line inside the range must not move the free end to a round number of a zero-based axis.
const base = {
  kind: "clustered",
  width: 480,
  height: 300,
  data: { categories: ["a", "b", "c", "d"], series: [{ name: "A", values: [1000, 950, 1040, 970] }] },
  scale: { min: 900 },
  decorations: { valueAxis: true },
} satisfies ChartConfig;

const top = (cfg: ChartConfig) =>
  Math.max(
    ...buildChart(cfg)
      .nodes.filter((n) => n.kind === "text" && /value-axis$/.test(n.name ?? ""))
      .map((n) => Number((n as { text: string }).text.replace(/,/g, ""))),
  );

const line = { name: "L", type: "line" as const, values: [960, 1000, 970, 990] };

describe("an axis with its minimum set", () => {
  const plain = top(base);
  const cases: [string, ChartConfig][] = [
    [
      "an Error row",
      {
        ...base,
        data: { ...base.data, series: [...base.data.series, { name: "Error", values: [5, 5, 5, 5] }] },
      },
    ],
    [
      "a Target row",
      {
        ...base,
        data: { ...base.data, series: [...base.data.series, { name: "Target", values: [1010, 960, 1060, 980] }] },
      },
    ],
    [
      "a value line inside the data",
      { ...base, decorations: { valueAxis: true, valueLines: [{ mode: "value", value: 1060 }] } },
    ],
    [
      "small multiples",
      {
        ...base,
        multiples: { columns: 2 },
        data: { ...base.data, series: [...base.data.series, ...base.data.series] },
      },
    ],
    [
      "a combo's line under the columns",
      { ...base, kind: "combo", data: { ...base.data, series: [...base.data.series, line] } },
    ],
  ];
  it.each(cases)("tops out near the data with %s", (_, cfg) => {
    expect(plain).toBeLessThanOrEqual(1100);
    expect(top(cfg)).toBeGreaterThanOrEqual(1000);
    expect(top(cfg)).toBeLessThanOrEqual(1100);
  });

  it("does the same for a set maximum under all-negative values", () => {
    const neg: ChartConfig = {
      ...base,
      data: { categories: ["a", "b", "c", "d"], series: [{ name: "A", values: [-1000, -950, -1040, -970] }] },
      scale: { max: -900 },
    };
    const foot = (cfg: ChartConfig) =>
      Math.min(
        ...buildChart(cfg)
          .nodes.filter((n) => n.kind === "text" && /value-axis$/.test(n.name ?? ""))
          .map((n) => Number((n as { text: string }).text.replace(/,/g, "").replace("−", "-"))),
      );
    const withError = {
      ...neg,
      data: { ...neg.data, series: [...neg.data.series, { name: "Error", values: [5, 5, 5, 5] }] },
    };
    expect(foot(neg)).toBeGreaterThanOrEqual(-1100);
    expect(foot(withError)).toBeGreaterThanOrEqual(-1100);
  });
});
