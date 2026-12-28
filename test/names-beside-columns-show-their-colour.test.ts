import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { RectNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/** Columns that stand side by side end at no level of their own: a list of black names beside them said nothing of which is which. */
const names = ["Online", "Retail", "Partner"];
const chart = (over: Partial<ChartConfig> = {}): ChartConfig => ({
  kind: "clustered",
  width: 480,
  height: 300,
  data: {
    categories: ["Q1", "Q2"],
    series: names.map((name, i) => ({
      name,
      values: [20 + i * 15, 52 - i],
      color: ["#111188", "#118811", "#aa5500"][i],
    })),
  },
  ...over,
});
const read = (cfg: ChartConfig) => {
  const { nodes } = buildChart(cfg);
  const chips = nodes.filter((n): n is RectNode => n.kind === "rect" && /^legend-chip-/.test(n.name ?? ""));
  const labels = nodes.filter((n): n is TextNode => n.kind === "text" && /^series-label-/.test(n.name ?? ""));
  return { chips, labels };
};

it("clustered columns are named in their own order, each with its colour", () => {
  const { chips, labels } = read(chart());
  expect(labels.map((l) => l.text)).toEqual(names);
  expect(chips.map((c) => c.fill)).toEqual(["#111188", "#118811", "#aa5500"]);
  labels.forEach((l, i) => {
    expect(chips[i].x + chips[i].w).toBeLessThan(l.x);
    expect(chips[i].y + chips[i].h / 2).toBeCloseTo(l.y + l.h / 2, 1);
    expect(l.x + l.w).toBeLessThanOrEqual(480);
  });
});

it("stacks side by side are named at their level, each with its colour", () => {
  const cfg = chart({ kind: "stacked" });
  cfg.data.series.forEach((s, i) => (s.stack = i === 2 ? 1 : 0));
  const { chips, labels } = read(cfg);
  expect(chips).toHaveLength(3);
  expect(labels.map((l) => l.text)).toEqual(["Partner", "Retail", "Online"].sort((a, b) => chipY(a) - chipY(b)));
  function chipY(name: string) {
    return chips.find((c) => c.name === `legend-chip-${names.indexOf(name)}`)!.y;
  }
});

it("the chip of a plan is hollow as its columns are", () => {
  const cfg = chart();
  cfg.data.series[1].scenario = "PL";
  expect(read(cfg).chips[1]).toMatchObject({ fill: "none", stroke: "#118811" });
});

it.each(["bar", "dot", "lollipop"] as const)("%s marks side by side are named in their own order", (barStyle) => {
  const { chips, labels } = read(chart({ decorations: { barStyle, segmentLabels: true } }));
  expect(labels.map((l) => l.text)).toEqual(names);
  expect(chips).toHaveLength(3);
});

it("the dots of a dumbbell share one line, and each name stands level with its own", () => {
  const { chips, labels } = read(chart({ decorations: { barStyle: "range", segmentLabels: true } }));
  // 52, 51 and 50 at the end: the first series is the highest.
  expect(labels.map((l) => l.text)).toEqual(names);
  const turned = chart({ decorations: { barStyle: "range", segmentLabels: true } });
  turned.data.series.forEach((s, i) => (s.values = [20, 30 + i * 10]));
  expect(read(turned).labels.map((l) => l.text)).toEqual([...names].reverse());
  expect(chips).toEqual([]);
});

it.each([
  ["one stack", chart({ kind: "stacked" })],
  ["one column", { ...chart(), data: { categories: ["Q1"], series: [{ name: "Online", values: [3] }] } }],
])("%s needs no key", (_, cfg) => {
  const { chips, labels } = read(cfg);
  expect(chips).toEqual([]);
  expect(labels.length).toBeGreaterThan(0);
});
