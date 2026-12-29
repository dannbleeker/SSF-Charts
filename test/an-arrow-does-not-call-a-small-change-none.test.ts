import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig, ChartKind } from "../src/core/types";
import type { TextNode } from "../src/core/scene";

/** "0%" under an arrow that points down: 1000 to 996. The tier of differences had the rule and the two arrows did not. */
const says = (kind: ChartKind, values: number[], decorations: ChartConfig["decorations"]) => {
  const cfg: ChartConfig = {
    kind,
    width: 480,
    height: 300,
    data: { categories: ["A", "B"], series: [{ name: "S", values }] },
    decorations,
  };
  const texts = buildChart(cfg).nodes.filter((n): n is TextNode => n.kind === "text");
  return texts.filter((n) => /^(diff|difference|cagr)-(label|text)$/.test(n.name ?? "")).map((n) => n.text);
};

it.each([
  [[1000, 996], "0.4%"],
  [[1000, 1004], "+0.4%"],
  [[100_000, 100_030], "+0.03%"],
  [[1000, 1006], "+1%"],
  [[1000, 1000], "0%"],
])("a difference arrow over %j", (values, text) => {
  for (const kind of ["clustered", "stacked", "line", "area"] as const)
    expect(says(kind, values, { difference: { from: 0, to: 1 } })[0].replace(/^[-−–]/, ""), kind).toBe(text);
});

it.each([
  [[100, 100.4], "+0.04% p.a."],
  [[100, 103], "+0.3% p.a."],
  [[100, 100], "0.0% p.a."],
])("a growth arrow over %j in ten years", (values, text) => {
  expect(says("clustered", values, { cagr: { from: 0, to: 1, periods: 10 } })).toEqual([text]);
});
