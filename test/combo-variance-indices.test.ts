import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import type { TextNode } from "../src/core/scene";

// The variance tier names its series by index into the config's series list. A combo
// hands its base chart the columns alone, so an index must be carried over to the
// column's own position, the way difference / cagr / callouts are.
const line = { name: "Margin", type: "line", values: [10, 12, 11] };
const act = { name: "Actual", values: [100, 120, 90] };
const plan = { name: "Plan", values: [110, 100, 90] };
const labels = (series: object[], variance: object) =>
  buildChart({
    kind: "combo",
    width: 640,
    height: 400,
    data: { categories: ["Q1", "Q2", "Q3"], series },
    decorations: { variance, valueAxis: true, categoryAxis: true },
  } as unknown as ChartConfig)
    .nodes.filter((n) => /^variance-label-/.test(n.name ?? ""))
    .map((n) => (n as TextNode).text);

describe("combo variance tier", () => {
  it("line series last (control)", () => {
    expect(labels([act, plan, line], { actual: 0, reference: 1 })).toEqual(["-10", "+20", "+0"]);
  });
  it("line series first: actual=1, reference=2 name Actual and Plan", () => {
    expect(labels([line, act, plan], { actual: 1, reference: 2 })).toEqual(["-10", "+20", "+0"]);
  });
  it("line series between the columns", () => {
    expect(labels([act, line, plan], { actual: 0, reference: 2 })).toEqual(["-10", "+20", "+0"]);
  });
  it("a variance that names the line draws no tier", () => {
    expect(labels([act, plan, line], { actual: 0, reference: 2 })).toEqual([]);
    expect(labels([act, plan, line], { actual: 2, reference: 0 })).toEqual([]);
    expect(labels([line, act, plan], { actual: 0, reference: 1 })).toEqual([]);
  });
});
