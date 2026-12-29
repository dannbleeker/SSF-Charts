import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import type { TextNode } from "../src/core/scene";

/**
 * The second axis of bars with a line stood on the legend's row, "0 ■Europe ■Margin % 10 15 20", without the numbers the names covered.
 */
const wide = { width: 480, height: 300, horizontal: true, title: "Revenue and margin" };
const years = ["2021", "2022", "2023", "2024", "2025"];
const europe = { name: "Europe", values: [120, 140, 160, 170, 190] };
const asia = { name: "Asia and the Pacific", values: [80, 90, 100, 130, 150] };
const margin = { name: "Margin %", values: [12, 14, 13, 16, 18], type: "line" as const };
const combo = { ...wide, kind: "combo" as const, secondaryAxis: true };
const charts: [string, ChartConfig, string[]][] = [
  ["bars", { ...combo, data: { categories: years, series: [europe, margin] } }, ["0", "5", "10", "15", "20"]],
  [
    "two kinds of bars",
    { ...combo, data: { categories: years, series: [europe, asia, margin] } },
    ["0", "5", "10", "15", "20"],
  ],
  [
    "no names",
    { ...combo, decorations: { seriesLabels: false }, data: { categories: years, series: [europe, margin] } },
    ["0", "5", "10", "15", "20"],
  ],
  [
    "a Pareto",
    { ...wide, kind: "clustered", pareto: true, data: { categories: years, series: [europe] } },
    ["0%", "50%", "100%"],
  ],
];

describe("sideways, the second axis prints every number, clear of the legend and the title", () => {
  const units = charts.map(([name, cfg, numbers]): (typeof charts)[0] => [
    `${name}, with a unit`,
    { ...cfg, valueAxisTitle: "DKK m" },
    numbers,
  ]);
  it.each([...charts, ...units])("%s", (_, cfg, numbers) => {
    const texts = buildChart(cfg).nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text);
    const axis = texts.filter((n) => n.name === "secondary-axis");
    expect(axis.map((n) => n.text)).toEqual(expect.arrayContaining(numbers));
    if (cfg.valueAxisTitle) expect(texts.some((n) => n.name === "value-axis-title")).toBe(true);
    for (const other of texts.filter((n) => /^(legend-|title|value-axis-title)/.test(n.name ?? "")))
      expect(axis[0].y, other.text).toBeGreaterThan(other.y + other.h / 2 + other.fontSize / 2);
  });
});
