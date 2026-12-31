import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { withNodeBudget } from "../src/core/node-budget";
import { stateFromConfig } from "../src/taskpane/pane-state";
import type { ChartConfig } from "../src/core/types";
import type { LineNode, TextNode } from "../src/core/scene";

describe("a waterfall re-opened with blank rows in its sheet", () => {
  it("writes the total mark on a series row, not on a blank one", () => {
    const state = stateFromConfig({
      kind: "waterfall",
      data: {
        categories: ["Start", "Price", "Volume", "End"],
        series: [
          { name: "Europe", values: [100, 20, -5, 115], stack: 0 },
          { name: "Asia", values: [null, 10, 8, 0], stack: 1 },
        ],
      },
      waterfall: { totalIndices: [3] },
    } as ChartConfig);
    const rows = state.sheet.cells;
    expect(rows[2].every((cell) => cell === "")).toBe(true);
    expect(rows[3][4]).toBe("e");
    expect(rows[1][4]).toBe("115");
  });
});

it("stops a callout's tail short of a waterfall's gap number", () => {
  for (let target = 106; target <= 116; target++) {
    const { nodes } = buildChart({
      kind: "waterfall",
      width: 480,
      height: 300,
      data: {
        categories: ["Start", "Price", "End"],
        series: [
          { name: "v", values: [100, 5, null] },
          { name: "Target", values: [null, null, target] },
        ],
      },
      waterfall: { totalIndices: [2] },
      decorations: { callouts: [{ text: "Record year", category: 2 }] },
    } as ChartConfig);
    const tail = nodes.find((n) => n.name === "callout-tail-0") as LineNode | undefined;
    const gap = nodes.find((n) => n.name === "target-gap-label-2") as TextNode;
    expect(gap).toBeDefined();
    if (!tail) continue;
    const through = Array.from({ length: 101 }, (_, k) => ({
      x: tail.x1 + ((tail.x2 - tail.x1) * k) / 100,
      y: tail.y1 + ((tail.y2 - tail.y1) * k) / 100,
    })).some((p) => Math.abs(p.x - gap.x - gap.w / 2) < 12 && p.y > gap.y + gap.h * 0.2 && p.y < gap.y + gap.h * 0.8);
    expect(through, `target ${target}`).toBe(false);
  }
});

it("scales a box plot to a median typed outside its whiskers", () => {
  const { nodes } = buildChart({
    kind: "boxplot",
    width: 480,
    height: 300,
    data: {
      categories: ["A"],
      series: ["Min", "Q1", "Median", "Q3", "Max"].map((name, i) => ({ name, values: [[2, 4, 60, 8, 10][i]] })),
    },
    decorations: { valueAxis: true },
  } as ChartConfig);
  const ticks = nodes.filter((n): n is TextNode => n.kind === "text" && /^value-axis/.test(n.name ?? ""));
  expect(Math.max(...ticks.map((t) => Number(t.text)))).toBeGreaterThanOrEqual(60);
});

it("builds a combo of many steep lines in seconds", () => {
  const categories = Array.from({ length: 1000 }, () => "");
  const cfg = {
    kind: "combo",
    width: 7199,
    height: 7199,
    style: { fontSize: 6 },
    data: {
      categories,
      series: [
        { name: "c", values: categories.map(() => null) },
        ...Array.from({ length: 40 }, (_, s) => ({
          name: "l",
          type: "line",
          values: categories.map((_, i) => (i % 2 ? 9 : 1 + (s % 3))),
        })),
      ],
    },
    decorations: { segmentLabels: true },
  } as ChartConfig;
  const start = performance.now();
  withNodeBudget(131072, () => buildChart(cfg));
  expect(performance.now() - start).toBeLessThan(7000);
}, 60000);
