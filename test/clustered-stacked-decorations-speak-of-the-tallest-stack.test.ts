import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

/**
 * A clustered-stacked chart (`stack: n`) scales its axis to the tallest single stack, and its decorations speak of
 * that stack too: the anchors published the sum of ALL stacks, so the mean line stood far above the bars, the
 * difference arrow had no length, the CAGR arrow ran through the title and a named series was pointed at the seam.
 */
const cs = (decorations: ChartConfig["decorations"], extra: ChartConfig["data"]["series"] = []): ChartConfig =>
  ({
    kind: "stacked",
    width: 480,
    height: 300,
    title: "Budget vs actual",
    data: {
      categories: ["2023", "2024", "2025"],
      series: [
        { name: "Pay (budget)", values: [50, 55, 60], stack: 0 },
        { name: "Other (budget)", values: [30, 32, 35], stack: 0 },
        { name: "Pay (actual)", values: [52, 58, 66], stack: 1 },
        { name: "Other (actual)", values: [28, 35, 36], stack: 1 },
        ...extra,
      ],
    },
    decorations,
  }) as ChartConfig;

const node = (c: ChartConfig, name: string) => buildChart(c).nodes.find((n) => n.name === name);
const rect = (c: ChartConfig, name: string) => {
  const n = node(c, name);
  if (n?.kind !== "rect") throw new Error("no rect " + name);
  return n;
};
const line = (c: ChartConfig, name: string) => {
  const n = node(c, name);
  if (n?.kind !== "line") throw new Error("no line " + name);
  return n;
};

describe("decorations on a clustered-stacked chart", () => {
  it("the mean line is the mean of the tallest stacks, not of every stack summed", () => {
    // tops 80, 93, 102
    const label = node(cs({ valueLines: [{ mode: "mean" }] }), "value-line-label-0");
    expect(label?.kind === "text" && label.text).toBe("Ø 92");
  });
  it("the difference arrow runs between the two tallest stacks", () => {
    const l = line(cs({ difference: { from: 0, to: 2 } }), "diff-line");
    expect(l.y1 - l.y2).toBeGreaterThan(20);
    const label = node(cs({ difference: { from: 0, to: 2 } }), "diff-label");
    // 80 to 102 is 27.5 %, and a half is rounded up.
    expect(label?.kind === "text" && label.text).toBe("+28%");
  });
  it("the CAGR arrow rises over the stacks and stays below the title", () => {
    const l = line(cs({ cagr: { from: 0, to: 2 } }), "cagr-line");
    expect(l.y2).toBeLessThan(l.y1);
    expect(Math.min(l.y1, l.y2)).toBeGreaterThan(24);
  });
  it("a callout naming a series points at that series' stack, not the seam between two", () => {
    const c = cs({ callouts: [{ text: "Wage deal", category: 2, series: 2 }] });
    const tail = line(c, "callout-tail-0");
    const seg = rect(c, "seg-2-2");
    expect(tail.x2).toBeGreaterThan(seg.x);
    expect(tail.x2).toBeLessThan(seg.x + seg.w);
  });
  it("a callout naming no series points at the tallest stack", () => {
    const c = cs({ callouts: [{ text: "Freeze", category: 1 }] });
    const tail = line(c, "callout-tail-0");
    const seg = rect(c, "seg-2-1"); // 58 + 35 = 93 beats 55 + 32 = 87
    expect(tail.x2).toBeGreaterThan(seg.x);
    expect(tail.x2).toBeLessThan(seg.x + seg.w);
  });
  it("an error bar stands on the tallest stack, at its top", () => {
    const c = cs({}, [{ name: "Error", values: [4, 5, 6] }]);
    const stem = line(c, "error-1");
    const seg = rect(c, "seg-3-1");
    expect(stem.x1).toBeCloseTo(seg.x + seg.w / 2, 1);
    // centred on the top of that stack: the cap above it is as far up as the one below is down
    expect((stem.y1 + stem.y2) / 2).toBeCloseTo(seg.y, 1);
  });
});
