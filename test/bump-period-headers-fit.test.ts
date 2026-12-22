import { describe, expect, it } from "vitest";
import { build, ink, overlaps, texts } from "./text-ink-overlap-helpers";

const bump = (categories: string[], extra: Record<string, unknown> = {}) =>
  build({
    kind: "line",
    decorations: { bump: true },
    data: {
      categories,
      series: [
        { name: "A", values: categories.map((_, i) => 1 + (i % 2)) },
        { name: "B", values: categories.map((_, i) => 2 - (i % 2)) },
      ],
    },
    ...extra,
  });

describe("bump period headers are fitted to the spacing between periods", () => {
  it("12 month names at 480x300 do not overprint each other", () => {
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
    expect(overlaps(texts(bump(months), /^period-/))).toEqual([]);
  });
  it("five 4-digit years with long series names at 320x200 / 14pt do not overprint each other", () => {
    const ns = build({
      kind: "line",
      decorations: { bump: true },
      width: 320,
      height: 200,
      style: { fontSize: 14 },
      data: {
        categories: ["2021", "2022", "2023", "2024", "2025"],
        series: [
          { name: "North including allocations", values: [1, 2, 1, 2, 1] },
          { name: "South including allocations", values: [2, 1, 2, 1, 2] },
        ],
      },
    });
    expect(overlaps(texts(ns, /^period-/))).toEqual([]);
  });
  it("a header that survives stays inside the chart, and ordinary headers keep the chart font", () => {
    const few = texts(bump(["Q1", "Q2", "Q3", "Q4"], { style: { fontSize: 10 } }), /^period-/);
    expect(few).toHaveLength(4);
    for (const t of few) expect(t.fontSize).toBe(10);
    for (const t of texts(
      bump([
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
      ]),
      /^period-/,
    )) {
      const i = ink(t);
      expect(i.x0).toBeGreaterThanOrEqual(-0.5);
      expect(i.x1).toBeLessThanOrEqual(480.5);
    }
  });
});
