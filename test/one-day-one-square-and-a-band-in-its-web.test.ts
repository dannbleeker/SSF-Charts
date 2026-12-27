import { expect, it } from "vitest";
import { buildChart, buildHarveyBall, type ChartConfig } from "../src/index";
import { valueExtent } from "../src/core/chart";
import { calendarRepeated } from "../src/core/layout/heatmap";

it("a calendar draws the last value of a day listed twice, on a scale of the values it draws", () => {
  const calendar = (categories: string[], values: (number | null)[]): ChartConfig => ({
    kind: "heatmap",
    width: 480,
    height: 200,
    heatmap: { calendar: true },
    data: { categories, series: [{ name: "Sales", values }] },
  });
  const cells = (cfg: ChartConfig) =>
    buildChart(cfg)
      .nodes.filter((n) => /^cell-\d+$/.test(n.name ?? ""))
      .map((n) => (n as { fill: string }).fill);
  const twice = calendar(["2026-01-05", "2026-01-06", "2026-01-06", "2026-01-07"], [1, 50, 9, 2]);
  expect(cells(twice)).toEqual(cells(calendar(["2026-01-05", "2026-01-06", "2026-01-07"], [1, 9, 2])));
  expect(calendarRepeated(twice)).toEqual(["2026-01-06"]);
  // A blank does not hide the day's value.
  expect(cells(calendar(["2026-01-05", "2026-01-06", "2026-01-06"], [1, 9, null]))).toEqual(
    cells(calendar(["2026-01-05", "2026-01-06"], [1, 9])),
  );
});

it("the peer band of a radar with a scale for each spoke stays in the web, whatever the pinned scale", () => {
  const { nodes, width, height } = buildChart({
    kind: "radar",
    width: 480,
    height: 300,
    radar: { perSpoke: true },
    decorations: { radarBand: true },
    scale: { min: 5 },
    data: {
      categories: ["Revenue", "Rate", "Cost"],
      series: [
        { name: "P1", values: [10, 0.4, 30] },
        { name: "P2", values: [20, 0.2, 10] },
        { name: "Us", values: [15, 0.3, 10] },
      ],
    },
  });
  const points = nodes.flatMap((n) => (n.kind === "polygon" && /^band-/.test(n.name ?? "") ? n.points : []));
  expect(points.length).toBeGreaterThan(5);
  for (const p of points) {
    expect(p.x).toBeGreaterThanOrEqual(0);
    expect(p.x).toBeLessThanOrEqual(width);
    expect(p.y).toBeLessThanOrEqual(height);
  }
});

it("a sideways chart, which draws no value line, does not make room for one in Same scale", () => {
  const chart = (horizontal: boolean): ChartConfig => ({
    kind: "clustered",
    width: 480,
    height: 300,
    horizontal,
    decorations: { valueLines: [{ mode: "value", value: 100 }] },
    data: { categories: ["A", "B"], series: [{ name: "S", values: [10, 20] }] },
  });
  expect(valueExtent(chart(false))!.max).toBe(100);
  expect(valueExtent(chart(true))!.max).toBe(20);
});

it("a Harvey ball of no number is an empty one", () => {
  expect(buildHarveyBall(NaN).desc).toBe("Harvey ball, 0% filled.");
});
