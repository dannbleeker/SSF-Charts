import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

const texts = (cfg: ChartConfig) => buildChart(cfg).nodes.filter((n): n is TextNode => n.kind === "text");
const named = (cfg: ChartConfig, name: string) => texts(cfg).find((t) => t.name === name);

describe("a Gantt's Today", () => {
  const gantt = (today: number): ChartConfig => ({
    kind: "gantt",
    width: 480,
    height: 250,
    data: {
      categories: ["Design", "Build"],
      series: [
        { name: "Start", values: [1, 4] },
        { name: "End", values: [5, 8] },
        { name: "Today", values: [today, null] },
      ],
    },
  });
  it.each([1, 5, 8, 10])("on day %i is written whole", (day) => {
    expect(named(gantt(day), "today-label")?.text).toBe("Today");
  });
});

it("the title of a combo has the whole chart's width beside a second axis too", () => {
  const combo = (secondaryAxis: boolean): ChartConfig => ({
    kind: "combo",
    width: 320,
    height: 300,
    secondaryAxis,
    title: "Revenue against units shipped by quarter, FY2025-2026 (all regions and all channels, restated)",
    numberFormat: { suffix: " DKK" },
    data: {
      categories: ["Q1", "Q2", "Q3", "Q4"],
      series: [
        { name: "Units", values: [5, 6, 7, 8] },
        { name: "Revenue", values: [200000000, 100000000, 300000000, 400000000] },
      ],
    },
  });
  const [one, two] = [false, true].map((s) => named(combo(s), "title"));
  expect(two).toEqual(one);
});

it("a waterfall's totals make its numbers no smaller when they are not shown", () => {
  const sizes = (opening: number) =>
    texts({
      kind: "waterfall",
      width: 320,
      height: 300,
      waterfall: { totalIndices: [0, 7] },
      data: {
        categories: ["Open", "B", "C", "D", "E", "F", "G", "End"],
        series: [{ name: "S", values: [opening, 5, 7, -3, 8, 2, 4, null] }],
      },
      decorations: { totals: false, segmentLabels: true },
    }).flatMap((t) => (t.name?.startsWith("label-") ? [t.fontSize] : []));
  expect(sizes(1234567890).length).toBeGreaterThan(0);
  expect(Math.min(...sizes(1234567890))).toBe(Math.min(...sizes(100)));
});
