import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { TextNode } from "../src/core/scene";

const label = (decimals: number, values: number[]): string => {
  const chart = buildChart({
    width: 760,
    height: 380,
    kind: "clustered",
    pareto: true,
    data: { categories: values.map((_, i) => `C${i}`), series: [{ name: "S", values }] },
    numberFormat: { decimals },
    decorations: { segmentLabels: true, totals: true },
  } as never);
  return (chart.nodes as TextNode[]).find((n) => n.kind === "text" && n.name === "combo-label-0-0")!.text;
};

describe("Pareto cumulative share is stored unrounded and shown to the authored precision", () => {
  it("decimals 2: 120 of 215 reads 55.81%, not a share pre-rounded to 0.1", () => {
    expect(label(2, [50, 120, 30, 10, 5])).toBe("55.81%");
  });
  it("decimals 3: a head category at 99.996% does not read 100.000%", () => {
    expect(label(3, [100000, 3, 1])).toBe("99.996%");
  });
  it("decimals 1 still reads the one-decimal share", () => {
    expect(label(1, [50, 120, 30, 10, 5])).toBe("55.8%");
  });
});
