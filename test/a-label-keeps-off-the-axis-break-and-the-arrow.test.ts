import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { BREAK_SKEW } from "../src/core/layout/frame";
import { textWidth, type SceneNode, type TextNode } from "../src/core/scene";
import type { ChartConfig, Decorations, Series } from "../src/core/types";

const named = (nodes: SceneNode[], name: string) => nodes.find((n) => n.name === name);
const texts = (nodes: SceneNode[], re: RegExp) =>
  nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text && re.test(n.name ?? ""));

describe("a bar's number stands clear of the axis break", () => {
  const error = { name: "Error", values: [50, 50, 50, 300] };
  const target = { name: "Target", values: [120, 180, 160, 2800] };
  const beside: Record<string, Series[]> = {
    "on its own": [],
    "beside an Error row": [error],
    "beside a Target row": [target],
    "beside a target in the cut": [{ name: "Target", values: [120, 180, 160, 1500] }],
    "beside both": [error, target],
  };
  for (const [what, rows] of Object.entries(beside))
    it(what, () => {
      let seen = 0;
      for (const kind of ["clustered", "stacked"] as const)
        for (const to of [1800, 2500])
          for (const from of [300, 800])
            for (const height of [200, 300, 400])
              for (const top of [3000, 3500]) {
                const { nodes } = buildChart({
                  kind,
                  width: 480,
                  height,
                  axisBreak: { from, to },
                  data: {
                    categories: ["A", "B", "C", "D"],
                    series: [{ name: "S", values: [100, 200, 150, top] }, ...rows],
                  },
                  decorations: { valueAxis: true, segmentLabels: true },
                });
                const band = named(nodes, "axis-break");
                if (band?.kind !== "rect") throw new Error("no break");
                for (const t of texts(nodes, /^label-/)) {
                  seen++;
                  const cy = t.y + t.h / 2;
                  const half = t.fontSize * 0.36;
                  const clear = cy + half <= band.y - 2.5 || cy - half >= band.y + band.h + 2.5;
                  expect(clear, `${kind} ${from}-${to} ${height} ${top}: ${t.text}`).toBe(true);
                }
              }
      expect(seen).toBeGreaterThan(50);
    });
});

describe("the end names of a slope and a bump chart start past a difference arrow at the last period", () => {
  const draw = (decorations: Partial<Decorations>, width: number) =>
    buildChart({
      kind: "line",
      width,
      height: 260,
      data: {
        categories: ["2020", "2024"],
        series: [
          { name: "Denmark", values: [4, 1] },
          { name: "Sweden", values: [2, 3] },
          { name: "Norway", values: [3, 2] },
        ],
      },
      decorations,
    } as ChartConfig).nodes;
  for (const [look, re] of [
    ["slope", /^slope-right-/],
    ["bump", /^bump-label-r-/],
  ] as const)
    for (const width of [300, 480, 720])
      it(`${look} at ${width}`, () => {
        const nodes = draw({ [look]: true, difference: { from: 0, to: 1, series: 0 } }, width);
        const arrow = nodes.filter((n) => n.kind === "line" && /^diff/.test(n.name ?? ""));
        const xs = arrow.flatMap((n) => (n.kind === "line" ? [n.x1, n.x2] : []));
        expect(xs.length).toBeGreaterThan(0);
        const ends = texts(nodes, /./).filter((t) => re.test(t.name ?? "") && /Denmark|Sweden|Norway/.test(t.text));
        expect(ends.length).toBeGreaterThan(0);
        for (const t of ends) {
          expect(t.x, t.name).toBeGreaterThan(Math.max(...xs));
          expect(t.x + textWidth(t.text, t.fontSize), t.name).toBeLessThanOrEqual(width);
        }
      });
});

describe("a logarithmic axis and numbers of zero or less", () => {
  const log = (values: number[], extra: Series[] = [], decorations: Partial<Decorations> = {}, kind = "clustered") =>
    buildChart({
      kind,
      width: 480,
      height: 300,
      logScale: true,
      data: { categories: ["A", "B", "C"], series: [{ name: "S", values }, ...extra] },
      decorations: { valueAxis: true, segmentLabels: true, ...decorations },
    } as ChartConfig).nodes;

  it("draws no target and no value line on its foot for one", () => {
    const nodes = log([10, 100, 1000], [{ name: "Target", values: [0, -5, 500] }], {
      valueLines: [
        { mode: "value", value: 0 },
        { mode: "value", value: 30 },
      ],
    });
    expect(nodes.flatMap((n) => (/^(target|value-line)-\d/.test(n.name ?? "") ? [n.name] : []))).toEqual([
      "value-line-0",
      "target-2",
    ]);
    expect(texts(nodes, /^value-line-label/).map((t) => t.text)).toEqual(["30"]);
  });

  it("is an ordinary axis where there is nothing over zero", () => {
    expect(log([-5, -10, -100], [], {}, "line").filter((n) => /^marker-/.test(n.name ?? ""))).toHaveLength(3);
    expect(texts(log([-5, -10, -100]), /^label-/).length).toBeGreaterThan(0);
  });
});

describe("what a whisker, a target or a line moves stays off the lines of the cut", () => {
  const rows: Series[][] = [
    [{ name: "Error", values: [50, 50, 50, 300] }],
    [{ name: "Target", values: [120, 180, 160, 2800] }],
    [
      { name: "Error", values: [50, 50, 50, 300] },
      { name: "Target", values: [120, 180, 160, 2800] },
    ],
  ];
  const chart = (kind: string, extra: Series[], height: number, to: number, top: number) =>
    buildChart({
      kind,
      width: 480,
      height,
      axisBreak: { from: 250, to },
      data: {
        categories: ["A", "B", "C", "D"],
        series: [{ name: "S", values: kind === "waterfall" ? [100, 150, top, -400] : [100, 200, 280, top] }, ...extra],
      },
      decorations: { valueAxis: true, segmentLabels: true, totals: true },
    } as ChartConfig).nodes;

  for (const kind of ["clustered", "stacked", "combo", "waterfall"])
    it(kind, () => {
      let seen = 0;
      for (const extra of rows)
        for (const height of [200, 300, 400])
          for (const to of [1800, 2500])
            for (const top of [2600, 3000]) {
              const nodes = chart(kind, extra, height, to, top);
              const band = named(nodes, "axis-break");
              if (band?.kind !== "rect") throw new Error("no break");
              for (const t of texts(nodes, kind === "waterfall" ? /^target-gap-label-/ : /^total-/)) {
                seen++;
                const cy =
                  t.valign === "bottom"
                    ? t.y + t.h - t.fontSize * 0.625
                    : t.valign === "top"
                      ? t.y + t.fontSize * 0.625
                      : t.y + t.h / 2;
                // The lines of the cut climb to the right, so what counts is where they pass this text.
                const climb = BREAK_SKEW * (1 - (2 * (t.x + t.w / 2 - band.x)) / band.w);
                for (const y of [band.y + climb, band.y + band.h + climb])
                  expect(Math.abs(cy - y), `${height} ${to} ${top}: ${t.name} ${t.text}`).toBeGreaterThan(
                    t.fontSize * 0.36,
                  );
              }
            }
      expect(seen).toBeGreaterThan(60);
    });

  it("draws the hatched gap of a target under the cut, as its bar is", () => {
    const names = chart("waterfall", rows[1], 300, 1800, 3000).map((n) => n.name);
    expect(names).toContain("target-gap-2");
    expect(names.indexOf("target-gap-2")).toBeLessThan(names.indexOf("axis-break"));
    expect(names.indexOf("bar-2")).toBeLessThan(names.indexOf("target-gap-2"));
  });
});

it("reads a bracketed change after any currency as a fall", async () => {
  const { buildKpiTile } = await import("../src/core/elements");
  const arrow = (delta: string) =>
    buildKpiTile({ label: "L", value: "1", delta }).nodes.some((n) => n.kind === "arrowhead");
  for (const fall of ["(5)", "DKK (5)", "DKK(5)", "kr. (5)", "kr(5)", "EUR (1.2m) vs PY", "£  (5)"])
    expect(arrow(fall), fall).toBe(true);
  for (const flat of ["DKK 5", "5 (of 9)"]) expect(arrow(flat), flat).toBe(false);
});

it("draws no text node for a title of characters that print nothing", () => {
  for (const blank of ["‌‍", "⁠", "­", "‎", "⠀"]) {
    const { nodes } = buildChart({
      kind: "stacked",
      width: 480,
      height: 300,
      title: blank,
      data: { categories: ["A"], series: [{ name: "S", values: [1] }] },
    } as ChartConfig);
    expect(nodes.some((n) => n.name === "title")).toBe(false);
  }
});

it("a segment that is wholly inside the cut prints no number there", () => {
  const cfg = {
    kind: "stacked",
    width: 900,
    height: 500,
    data: {
      categories: ["North", "South", "West"],
      series: [
        { name: "A", values: [2000, 140, 80] },
        { name: "B", values: [50, 0, 30] },
        { name: "C", values: [40, 1600, 40] },
      ],
    },
    decorations: { segmentLabels: true, totals: true },
  } as ChartConfig;
  const numbers = (c: ChartConfig) => buildChart(c).nodes.flatMap((n) => (n.name === "label-2-1" ? [n] : []));
  expect(numbers(cfg)).toHaveLength(1);
  expect(numbers({ ...cfg, axisBreak: { from: 130, to: 1800 } })).toEqual([]);
});
