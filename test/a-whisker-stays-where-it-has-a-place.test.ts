import { expect, it } from "vitest";
import { buildChart, valueExtent } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";

const lineMarks = (cfg: ChartConfig) => buildChart(cfg).nodes.filter((n) => /^(error|target)/.test(n.name ?? ""));

it("a bump chart draws no whisker or target tick: its axis counts ranks", () => {
  const marks = lineMarks({
    kind: "line",
    width: 480,
    height: 300,
    decorations: { bump: true },
    data: {
      categories: ["Q1", "Q2", "Q3"],
      series: [
        { name: "A", values: [100, 120, 90] },
        { name: "B", values: [80, 130, 70] },
        { name: "Error", values: [200, 200, 200] },
        { name: "Target", values: [150, 150, 150] },
      ],
    },
  });
  expect(marks).toEqual([]);
});

it("a sparkline's cap stays on the chart", () => {
  const marks = lineMarks({
    kind: "line",
    width: 240,
    height: 120,
    decorations: { sparkline: true, seriesLabels: false },
    data: {
      categories: ["Q1", "Q2", "Q3"],
      series: [
        { name: "A", values: [10, 12, 9] },
        { name: "B", values: [8, 13, 7] },
        { name: "Error", values: [1, 1, 1] },
      ],
    },
  });
  expect(marks.length).toBeGreaterThan(0);
  for (const n of marks)
    if (n.kind === "line")
      for (const x of [n.x1, n.x2]) {
        expect(x).toBeGreaterThanOrEqual(0);
        expect(x).toBeLessThanOrEqual(240);
      }
});

it("Same Scale's range of a sparkline is the same wherever its band rows are listed", () => {
  const rows = (bandsFirst: boolean) => {
    const own = [{ name: "A", values: [100, 110, 105] }];
    const band = [
      { name: "Band low", values: [0, 0, 0] },
      { name: "Band high", values: [1, 1, 1] },
    ];
    const error = { name: "Error", values: [5, 5, 5] };
    return valueExtent({
      kind: "line",
      width: 240,
      height: 120,
      decorations: { sparkline: true },
      data: {
        categories: ["Q1", "Q2", "Q3"],
        series: [...(bandsFirst ? [...band, ...own] : [...own, ...band]), error],
      },
    });
  };
  expect(rows(true)).toEqual(rows(false));
});
