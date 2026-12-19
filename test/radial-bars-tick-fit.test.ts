import { describe, expect, it } from "vitest";
import { build, overlaps, texts } from "./text-ink-overlap-helpers";

describe("radial bars fit their ring tick labels to the ring gap", () => {
  it("ring tick labels do not stack on each other (24pt font on 200x150)", () => {
    const ns = build({
      kind: "radar",
      radar: { bars: true },
      width: 200,
      height: 150,
      style: { fontSize: 24 },
      data: { categories: ["a", "b", "c"], series: [{ name: "v", values: [1, 2, 3] }] },
    });
    expect(overlaps(texts(ns, /^tick-/))).toEqual([]);
  });
  it("an ordinary radial bar chart keeps its ticks at 0.85 of the chart font", () => {
    const ns = build({
      kind: "radar",
      radar: { bars: true },
      style: { fontSize: 10 },
      data: { categories: ["North", "South", "East", "West"], series: [{ name: "v", values: [4, 8, 6, 2] }] },
    });
    expect(texts(ns, /^tick-/).length).toBeGreaterThan(0);
    for (const t of texts(ns, /^tick-/)) expect(t.fontSize).toBe(8.5);
  });
});
