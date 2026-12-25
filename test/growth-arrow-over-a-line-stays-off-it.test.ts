import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

/**
 * The rule that lowers a growth arrow into a peak's bar, so that it does not strike the peak's number, fired where the arrow was clear
 * already and on line charts, where just under the number is the data line itself.
 */
const line = (cfg: ChartConfig, name: string) => {
  const n = buildChart(cfg).nodes.find((x) => x.name === name);
  if (n?.kind !== "line") throw new Error(`no ${name}`);
  return n;
};
const heightAt = (l: { x1: number; y1: number; x2: number; y2: number }, x: number) =>
  l.y1 + ((l.y2 - l.y1) * (x - l.x1)) / (l.x2 - l.x1);

describe("a growth arrow with room to pass over every number", () => {
  it("stands over the points of a line chart", () => {
    const cfg: ChartConfig = {
      kind: "line",
      width: 480,
      height: 300,
      title: "Revenue",
      data: { categories: ["C1", "C2", "C3", "C4"], series: [{ name: "A", values: [74, 113, 86, 102] }] },
      decorations: { segmentLabels: true, cagr: { from: 0, to: 3 } },
    };
    const arrow = line(cfg, "cagr-line");
    const label = buildChart(cfg).nodes.find((n) => n.kind === "text" && n.text === "113");
    if (label?.kind !== "text") throw new Error("no label");
    expect(heightAt(arrow, label.x + label.w / 2)).toBeLessThan(label.y + label.h - label.fontSize);
  });

  it("does not drop among the points of an untitled line chart whose peak it cannot clear", () => {
    const cfg: ChartConfig = {
      kind: "line",
      width: 480,
      height: 300,
      data: {
        categories: ["C1", "C2", "C3", "C4", "C5", "C6", "C7", "C8"],
        series: [{ name: "A", values: [47, 95, 61, 89, 132, 46, 138, 98] }],
      },
      decorations: { segmentLabels: true, cagr: { from: 0, to: 7 } },
    };
    const arrow = line(cfg, "cagr-line");
    const label = buildChart(cfg).nodes.find((n) => n.kind === "text" && n.text === "95");
    if (label?.kind !== "text") throw new Error("no label");
    expect(heightAt(arrow, label.x + label.w / 2)).toBeLessThan(label.y);
  });

  it("stands over the totals of a stacked chart", () => {
    const cfg: ChartConfig = {
      kind: "stacked",
      width: 480,
      height: 300,
      title: "Revenue",
      data: {
        categories: ["C1", "C2", "C3", "C4", "C5", "C6", "C7", "C8"],
        series: [
          { name: "A", values: [62, 88, 91, 70, 95, 89, 90, 102] },
          { name: "B", values: [31, 44, 46, 35, 48, 45, 45, 51] },
        ],
      },
      decorations: { totals: true, segmentLabels: true, seriesLabels: true, cagr: { from: 0, to: 3 } },
    };
    const arrow = line(cfg, "cagr-line");
    for (const name of ["total-1", "total-2"]) {
      const t = buildChart(cfg).nodes.find((n) => n.name === name);
      if (t?.kind !== "text") throw new Error(name);
      expect(heightAt(arrow, t.x + t.w / 2), name).toBeLessThan(t.y + t.h - t.fontSize);
    }
  });
});

describe("a difference arrow for a series the chart no longer has", () => {
  it("still has its room beside the series names, as it is drawn for the whole chart", () => {
    const at = (series?: number) =>
      line(
        {
          kind: "line",
          width: 480,
          height: 300,
          data: {
            categories: ["a", "b", "c", "d"],
            series: [
              { name: "North region", values: [50, 60, 80, 110] },
              { name: "South", values: [20, 30, 35, 40] },
            ],
          },
          decorations: { seriesLabels: true, difference: { from: 0, to: 3, series } },
        },
        "diff-line",
      ).x1;
    expect(at(9)).toBe(at());
    expect(at(-1)).toBe(at());
  });
});
