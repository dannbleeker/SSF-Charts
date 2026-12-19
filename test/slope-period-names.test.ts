import { describe, expect, it } from "vitest";
import { build, overlaps, texts } from "./text-ink-overlap-helpers";

const slope = (categories: string[]) =>
  build({
    kind: "line",
    decorations: { slope: true },
    data: {
      categories,
      series: [
        { name: "A", values: categories.map((_, i) => 1 + i) },
        { name: "B", values: categories.map((_, i) => 4 - i) },
      ],
    },
  });

describe("a slope chart names every period, not just the first and last", () => {
  it("four periods get four names", () => {
    const ns = slope(["2022", "2023", "2024", "2025"]);
    expect(texts(ns, /^category-/).map((t) => t.text)).toEqual(["2022", "2023", "2024", "2025"]);
  });
  it("two periods keep their two names, and the rails stay at the ends", () => {
    const ns = slope(["Before", "After"]);
    expect(texts(ns, /^category-/).map((t) => t.text)).toEqual(["Before", "After"]);
    expect(ns.filter((n) => /^slope-rail-/.test(n.name ?? "")).length).toBe(2);
  });
  it("twelve long names are fitted, not overprinted", () => {
    const months = [
      "January",
      "February",
      "March",
      "April",
      "May",
      "June",
      "July",
      "August",
      "September",
      "October",
      "November",
      "December",
    ];
    expect(overlaps(texts(slope(months), /^category-/))).toEqual([]);
  });
});
