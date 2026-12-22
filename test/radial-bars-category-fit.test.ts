import { describe, expect, it } from "vitest";
import { build, overlaps, texts } from "./text-ink-overlap-helpers";

const cats24 = Array.from({ length: 24 }, (_, i) => `Category number ${i + 1}`);

describe("radial bars fit their category names like the radar web", () => {
  it("24 category names do not overprint each other at the default font", () => {
    const ns = build({
      kind: "radar",
      radar: { bars: true },
      data: { categories: cats24, series: [{ name: "v", values: cats24.map((_, i) => i + 1) }] },
    });
    expect(overlaps(texts(ns, /^category-/))).toEqual([]);
  });
  it("an ordinary radial bar chart keeps all its names at the chart font", () => {
    const ns = build({
      kind: "radar",
      radar: { bars: true },
      style: { fontSize: 10 },
      data: { categories: ["North", "South", "East", "West"], series: [{ name: "v", values: [4, 8, 6, 2] }] },
    });
    expect(texts(ns, /^category-/)).toHaveLength(4);
    for (const t of texts(ns, /^category-/)) expect(t.fontSize).toBe(10);
  });
});
