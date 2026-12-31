import { describe, it, expect } from "vitest";
import { buildChart } from "../src/core/chart";
import { inkBox } from "../src/core/band-labels";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";
import type { SceneNode, LineNode } from "../src/core/scene";

type Text = Extract<SceneNode, { kind: "text" }>;
const texts = (cfg: ChartConfig, name: RegExp): Text[] =>
  buildChart(cfg).nodes.filter((n): n is Text => n.kind === "text" && !!n.text && name.test(n.name ?? ""));

/** Whether a line runs through the middle of a number. */
const crossed = (t: Text, l: LineNode): boolean => {
  const b = inkBox(t);
  for (let i = 0; i <= 200; i++) {
    const x = l.x1 + ((l.x2 - l.x1) * i) / 200;
    const y = l.y1 + ((l.y2 - l.y1) * i) / 200;
    if (x > b.x + b.w * 0.2 && x < b.x + b.w * 0.8 && y > b.y + b.h * 0.25 && y < b.y + b.h * 0.75) return true;
  }
  return false;
};
const linesNamed = (cfg: ChartConfig, name: RegExp): LineNode[] =>
  buildChart(cfg).nodes.filter((n): n is LineNode => n.kind === "line" && name.test(n.name ?? ""));

describe("a combo's arrow and line numbers", () => {
  it("keeps a difference arrow off the second axis's numbers", () => {
    for (const [width, height] of [
      [480, 300],
      [360, 240],
    ]) {
      const cfg: ChartConfig = {
        kind: "combo",
        width,
        height,
        data: {
          categories: ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug"],
          series: [
            { name: "Sales", values: [90, 84, 78, 72, 66, 60, 54, 48] },
            { name: "Margin %", type: "line", values: [20, 23, 26, 29, 32, 35, 38, 41] },
          ],
        },
        decorations: { difference: { from: 0, to: 7 } },
        secondaryAxis: true,
      };
      const arrows = linesNamed(cfg, /^diff-arrow$|^diff-line$/);
      expect(arrows.length).toBeGreaterThan(0);
      const ticks = texts(cfg, /^secondary-axis/);
      expect(ticks.length).toBeGreaterThan(2);
      for (const t of ticks) {
        const box = inkBox(t);
        for (const a of arrows) if (a.x1 === a.x2) expect(box.x).toBeGreaterThan(a.x1 + 3);
      }
    }
  });

  it("moves a line number off a waterfall's dashed rule", () => {
    const cfg: ChartConfig = {
      kind: "combo",
      width: 360,
      height: 240,
      title: "Revenue and margin",
      data: {
        categories: ["North", "EMEA", "APAC", "Core", "Benelux", "Nordics"],
        series: [
          { name: "West", values: [0, null, 60, 0, 12, null] },
          { name: "South", values: [35, null, 0, null, 35, null] },
          { name: "Margin %", values: [12, 29, 16, 9, 26, 36], type: "line" },
        ],
      },
      style: { fontSize: 8 },
      decorations: { totals: true },
      combo: { columns: "waterfall" },
    };
    const rules = linesNamed(cfg, /^(connector-|empty-bridge-|spacer-bridge-)/);
    const labels = texts(cfg, /^combo-label-/);
    expect(labels.map((t) => t.text)).toContain("29");
    for (const t of labels) for (const r of rules) expect(crossed(t, r), `${t.text} on ${r.name}`).toBe(false);
  });

  it("chooses the column and line numbers together on the finished chart", () => {
    const cfg: ChartConfig = {
      kind: "combo",
      width: 640,
      height: 300,
      data: {
        categories: ["C0", "C1", "C2", "C3", "C4", "C5"],
        series: [
          { name: "S0", values: [72, 94, 96, 30, 24, 38] },
          { name: "S1", values: [96, 41, 29, 25, 11, 83] },
          { name: "S2", values: [45, 48, 66, 11, 18, 3] },
          { name: "Line 0", type: "line", values: [57, 18, 100, 39, 79, 30] },
          { name: "Line 1", type: "line", values: [82, 66, 7, 19, 27, 0] },
        ],
      },
      decorations: { segmentLabels: true, totals: true },
      style: { fontSize: 14 },
    };
    expect(texts(cfg, /^combo-label-/).map((t) => t.text)).toContain("19");
    const lines = linesNamed(cfg, /^combo-line-/);
    for (const t of texts(cfg, /^label-\d/))
      for (const l of lines) expect(crossed(t, l), `${t.text} on ${l.name}`).toBe(false);
  });

  const users = (columns: "stacked" | "area" | "waterfall", width: number, height: number): ChartConfig => ({
    kind: "combo",
    width,
    height,
    data: {
      categories: ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug"],
      series: [
        { name: "Sales", values: [48, 54, 60, 66, 72, 78, 84, 90] },
        { name: "Users", type: "line", values: [20, 23, 26, 29, 32, 35, 38, 41].map((v) => v * 1e6) },
      ],
    },
    decorations: { difference: { from: 0, to: 7 } },
    secondaryAxis: true,
    combo: { columns },
  });

  it("keeps a long second axis whole beside the arrow, whatever the columns", () => {
    for (const columns of ["stacked", "area", "waterfall"] as const)
      for (const [width, height] of [
        [480, 300],
        [640, 360],
      ]) {
        const cfg = users(columns, width, height);
        const ticks = texts(cfg, /^secondary-axis/);
        expect(ticks.length, `${columns} ${width}`).toBeGreaterThan(4);
        const [arrow] = linesNamed(cfg, /^diff-line$/);
        for (const t of ticks) expect(inkBox(t).x, `${columns} ${width} ${t.text}`).toBeGreaterThan(arrow.x1 + 3);
      }
  });

  it("starts the second axis past the arrow where no series name holds the margin", () => {
    const cfg: ChartConfig = {
      ...sampleConfig("combo"),
      width: 360,
      height: 260,
      secondaryAxis: true,
      decorations: { totals: true, segmentLabels: true, seriesLabels: false, difference: { from: 0, to: 3 } },
    };
    const [arrow] = linesNamed(cfg, /^diff-line$/);
    for (const t of texts(cfg, /^secondary-axis/)) expect(inkBox(t).x).toBeGreaterThan(arrow.x1 + 3);
  });

  it("starts a line's own name past the arrow", () => {
    const cfg = users("stacked", 360, 240);
    cfg.data.series[1] = { name: "Margin %", type: "line", values: [20, 23, 26, 29, 32, 35, 38, 41] };
    const [arrow] = linesNamed(cfg, /^diff-line$/);
    const [name] = texts(cfg, /^combo-series-label-/);
    expect(inkBox(name).x).toBeGreaterThan(arrow.x1 + 4);
  });

  it("puts the change over a number of the second axis before it puts it over a name", () => {
    const cfg: ChartConfig = {
      kind: "combo",
      width: 420,
      height: 260,
      style: { fontSize: 18 },
      secondaryAxis: true,
      data: {
        categories: ["2023", "2024", "2025", "2026"],
        series: [
          { name: "EMEA", values: [40, 55, 60, 72] },
          { name: "West", values: [30, 35, 45, 50] },
          { name: "Margin %", type: "line", values: [12, 18, 15, 22] },
        ],
      },
      decorations: { difference: { from: 0, to: 3 }, totals: true, segmentLabels: true, seriesLabels: true },
    };
    const [caption] = texts(cfg, /^diff-label$/);
    const a = inkBox(caption);
    for (const t of texts(cfg, /series-label|secondary-axis/)) {
      const b = inkBox(t);
      const apart = a.x + a.w <= b.x || b.x + b.w <= a.x || a.y + a.h <= b.y || b.y + b.h <= a.y;
      expect(apart, t.text).toBe(true);
    }
  });

  it("keeps the second axis's zero off the end of the zero line", () => {
    const cfg: ChartConfig = {
      kind: "combo",
      width: 620,
      height: 420,
      data: {
        categories: ["Q1", "Q2", "Q3", "Q4", "Q5"],
        series: [
          { name: "A", values: [40, 50, 55, 60, 70] },
          { name: "Net", type: "line", values: [5, 6, 7, 8, 9] },
        ],
      },
      decorations: { difference: { from: 0, to: 4 } },
      secondaryAxis: true,
    };
    const [base] = linesNamed(cfg, /^baseline$/);
    const [zero] = texts(cfg, /^secondary-axis/).filter((t) => t.text === "0");
    expect(inkBox(zero).x).toBeGreaterThanOrEqual(base.x2);
  });

  it("leaves out a value line's number that would leave the top of a short chart", () => {
    const cfg: ChartConfig = {
      ...sampleConfig("clustered"),
      width: 300,
      height: 60,
      style: { fontSize: 32 },
      decorations: { valueLines: [{ mode: "mean" }, { mode: "value", value: 100 }] },
    };
    for (const t of texts(cfg, /^value-line-label-/)) expect(t.y).toBeGreaterThanOrEqual(0);
  });

  it("builds a combo of many columns and lines in seconds", () => {
    const names = (n: number, p: string) => Array.from({ length: n }, (_, i) => `${p}${i}`);
    const values = (i: number) => Array.from({ length: 400 }, (_, c) => ((c * 7 + i * 13) % 90) + 5);
    const cfg: ChartConfig = {
      kind: "combo",
      width: 16000,
      height: 6000,
      data: {
        categories: names(400, "C"),
        series: [
          ...names(20, "S").map((name, i) => ({ name, values: values(i) })),
          ...names(90, "L").map((name, i) => ({ name, type: "line" as const, values: values(i + 20) })),
        ],
      },
      decorations: { segmentLabels: true },
    };
    const start = performance.now();
    buildChart(cfg);
    expect(performance.now() - start).toBeLessThan(25_000);
  }, 120_000);
});
