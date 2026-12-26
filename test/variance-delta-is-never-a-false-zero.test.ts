import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

// A delta that rounds to zero read "+0" over a green bar and "0" under a red one.
const said = (actual: number[], plan: number[], mode?: "percent", numberFormat?: object) =>
  buildChart({
    kind: "clustered",
    width: 480,
    height: 300,
    data: {
      categories: actual.map((_, i) => `C${i}`),
      series: [
        { name: "Plan", values: plan },
        { name: "Actual", values: actual },
      ],
    },
    ...(numberFormat ? { numberFormat } : {}),
    decorations: { variance: { actual: 1, reference: 0, mode } },
  } as ChartConfig)
    .nodes.filter((n) => n.name?.startsWith("variance-label-"))
    .map((n) => (n as { text: string }).text);

describe("the variance tier's numbers", () => {
  it("shows a small delta with the decimals it needs", () => {
    expect(said([100.2, 99.8, 110, 100], [100, 100, 100, 100])).toEqual(["+0.2", "-0.2", "+10", "+0"]);
    expect(said([100.2, 99.8, 110], [100, 100, 100], "percent")).toEqual(["+0.2%", "-0.2%", "+10%"]);
  });
  it("keeps the author's decimals, and rounding noise is zero", () => {
    expect(said([100.2, 110], [100, 100], undefined, { decimals: 0 })).toEqual(["+0", "+10"]);
    expect(said([0.1 + 0.2, 40], [0.3, 30])).toEqual(["+0", "+10"]);
  });
});
