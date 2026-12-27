import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { RectNode, TextNode } from "../src/core/scene";

describe("a log axis keeps the smallest bar and prints distinct tick labels", () => {
  it("the floor is below an exact power of ten, so [1,10,100,1000] draws its 1", () => {
    const sc = buildChart({
      kind: "clustered",
      width: 480,
      height: 300,
      logScale: true,
      data: { categories: ["A", "B", "C", "D"], series: [{ name: "S", values: [1, 10, 100, 1000] }] },
      decorations: { segmentLabels: true, valueAxis: true, categoryAxis: true },
    } as never);
    const bar = (i: number) => sc.nodes.find((n) => n.name === `seg-0-${i}`) as RectNode | undefined;
    const labels = sc.nodes.filter((n): n is TextNode => n.kind === "text" && /^label-/.test(n.name ?? ""));
    expect(bar(0)?.h ?? 0, "bar for value 1").toBeGreaterThan(1);
    expect(
      labels.map((l) => l.text),
      "value labels drawn",
    ).toContain("1");
    // each decade is one step taller than the last
    expect((bar(1)?.h ?? 0) - (bar(0)?.h ?? 0)).toBeCloseTo((bar(2)?.h ?? 0) - (bar(1)?.h ?? 0), 3);
  });

  it("a minimum that is not a power of ten keeps its own decade floor", () => {
    const sc = buildChart({
      kind: "clustered",
      width: 480,
      height: 300,
      logScale: true,
      data: { categories: ["A", "B"], series: [{ name: "S", values: [3, 300] }] },
      decorations: { valueAxis: true },
    } as never);
    const ticks = sc.nodes
      .filter((n): n is TextNode => n.kind === "text" && n.name === "value-axis")
      .map((n) => n.text);
    expect(ticks).toEqual(["1", "10", "100", "1,000"]);
  });

  for (const kind of ["clustered", "line"] as const)
    it(`${kind}: decimals 0 over data below 1 prints no duplicate tick label`, () => {
      const sc = buildChart({
        kind,
        width: 480,
        height: 300,
        logScale: true,
        numberFormat: { decimals: 0 },
        data: { categories: ["A", "B", "C", "D"], series: [{ name: "S", values: [0.02, 0.5, 3, 40] }] },
        decorations: { valueAxis: true, categoryAxis: true },
      } as never);
      const ticks = sc.nodes
        .filter((n): n is TextNode => n.kind === "text" && n.name === "value-axis")
        .map((n) => n.text);
      expect(ticks.length).toBeGreaterThan(0);
      expect(new Set(ticks).size, `tick labels: ${ticks.join(" | ")}`).toBe(ticks.length);
    });
});

it("a value under 1 keeps its digits beside values in the hundreds", () => {
  const texts = (kind: string, format = {}) =>
    buildChart({
      kind,
      width: 480,
      height: 300,
      logScale: true,
      numberFormat: format,
      data: { categories: ["A", "B", "C", "D"], series: [{ name: "S", values: [0.001, 0.1, 12, 300] }] },
      decorations: { segmentLabels: true, valueAxis: true },
    } as never).nodes.flatMap((n) => (n.kind === "text" && /label-0-\d$/.test(n.name ?? "") ? [n.text] : []));
  for (const kind of ["line", "clustered"]) {
    expect(texts(kind), kind).toEqual(["0.0010", "0.10", "12", "300"]);
    expect(texts(kind, { decimals: 1 }), kind).toEqual(["0.0", "0.1", "12.0", "300.0"]);
  }
});

it("a combo's lines print a value under 1 as its columns do on their log axis, and a sideways line chart is not logarithmic", () => {
  const texts = (over: object, re: RegExp) =>
    buildChart({
      width: 480,
      height: 300,
      logScale: true,
      data: {
        categories: ["A", "B", "C"],
        series: [
          { name: "S", values: [0.001, 20, 300] },
          { name: "L", type: "line", values: [0.002, 40, 500] },
        ],
      },
      decorations: { segmentLabels: true, valueAxis: true },
      ...over,
    } as never).nodes.flatMap((n) => (n.kind === "text" && re.test(n.name ?? "") ? [n.text] : []));
  expect(texts({ kind: "combo", combo: { columns: "clustered" } }, /^combo-label-/)).toContain("0.0020");
  const sideways = texts({ kind: "line", horizontal: true }, /label-/);
  expect(sideways).toContain("300");
  expect(sideways.some((t) => t.startsWith("0.00"))).toBe(false);
});

it("two values under ten on a log axis are told apart beside one in the thousands, and a whole one stays whole", () => {
  for (const kind of ["clustered", "line"] as const) {
    const texts = buildChart({
      kind,
      width: 480,
      height: 300,
      logScale: true,
      data: { categories: ["A", "B", "C", "D"], series: [{ name: "S", values: [1.5, 2.4, 3, 4500] }] },
      decorations: { segmentLabels: true },
    }).nodes.flatMap((n) => (n.kind === "text" ? [n.text] : []));
    expect(texts).toEqual(expect.arrayContaining(["2.4", "3", "4,500"]));
  }
});
