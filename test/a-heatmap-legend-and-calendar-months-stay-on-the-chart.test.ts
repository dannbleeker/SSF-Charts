import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import type { TextNode } from "../src/core/scene";

// A short heatmap drops its legend's zero with the two ends, and a calendar drops month names with no line for them.

const texts = (cfg: unknown) =>
  buildChart(cfg as ChartConfig).nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text);

const diverging = {
  kind: "heatmap",
  title: "T",
  style: { fontSize: 24 },
  data: {
    categories: ["Q1", "Q2", "Q3", "Q4"],
    series: [
      { name: "North", values: [42, -48, 51, -58] },
      { name: "South", values: [-30, 34, -31, 36] },
    ],
  },
};

describe("a diverging heatmap's legend on a short chart", () => {
  it.each([60, 64, 68, 72, 76, 80])("marks zero only with its ends, no bigger than they are (%i high)", (height) => {
    for (const width of [120, 240, 480]) {
      const all = texts({ ...diverging, width, height });
      const zero = all.find((n) => n.name === "legend-zero");
      if (!zero) continue;
      const min = all.find((n) => n.name === "legend-min");
      expect(min, `${width}x${height}`).toBeDefined();
      expect(zero.fontSize).toBe(min!.fontSize);
      expect(zero.y + zero.h).toBeLessThanOrEqual(height + 0.01);
    }
  });
});

describe("a calendar too short for its month names", () => {
  it.each([
    [300, 60, 24],
    [480, 40, 18],
  ])("leaves them out (%i x %i at %i pt)", (width, height, fontSize) => {
    const categories = Array.from({ length: 90 }, (_, i) =>
      new Date(Date.UTC(2026, 0, 1 + i)).toISOString().slice(0, 10),
    );
    const all = texts({
      kind: "heatmap",
      heatmap: { calendar: true },
      title: "Visits",
      width,
      height,
      style: { fontSize },
      data: { categories, series: [{ name: "v", values: categories.map((_, i) => (i * 7) % 23) }] },
    });
    for (const month of all.filter((n) => n.name?.startsWith("month-")))
      expect(month.y + month.h / 2 + month.fontSize / 2).toBeLessThanOrEqual(height);
  });
});
