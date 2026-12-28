import { describe, expect, it } from "vitest";
import { buildChart, describeChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { textsOf } from "./helpers/label-ink";

/** The engine's "Other" and the user's own were two entries of one name: a legend, a pie or a plan with "Other" twice. */
const size = { width: 700, height: 400 };
const texts = (cfg: ChartConfig) => textsOf(buildChart(cfg)).map((n) => n.text);
const others = (cfg: ChartConfig) => texts(cfg).filter((t) => /^Other\b/.test(t));

describe("a chart whose own data has an Other", () => {
  it.each(["stacked", "clustered", "stacked100"] as const)("%s: the rest goes into that series", (kind) => {
    const rows: [string, number][] = [
      ["Hardware", 50],
      ["Other", 45],
      ["Services", 20],
      ["Support", 10],
    ];
    const cfg: ChartConfig = {
      ...size,
      kind,
      data: { categories: ["2025"], series: rows.map(([name, v]) => ({ name, values: [v] })) },
      otherBucket: { max: 3 },
      decorations: { seriesLabels: true, segmentLabels: true, totals: false },
    };
    expect(others(cfg)).toEqual(["Other"]);
    expect(buildChart(cfg).desc).toContain("3 data series: Hardware, Services, Other");
    if (kind !== "stacked100") expect(texts(cfg)).toContain("55");
  });

  it("a pie's Other slice takes the category of that name with it", () => {
    const cfg: ChartConfig = {
      ...size,
      kind: "pie",
      data: { categories: ["A", "B", "C", "Other"], series: [{ name: "S", values: [60, 20, 10, 10] }] },
      pie: { breakout: [2] },
    };
    const slices = buildChart(cfg).nodes.flatMap((n) => (/^slice-/.test(n.name ?? "") ? [n.name] : []));
    expect(slices.sort()).toEqual(["slice-0", "slice-1", "slice-other"]);
  });

  it("a plan's tasks without an owner join the owner of that name, last", () => {
    const day = (s: string) => Date.parse(s) / 864e5;
    const cfg: ChartConfig = {
      ...size,
      kind: "gantt",
      gantt: { lanes: "owner" },
      data: {
        categories: ["Design | Other", "Build | Ann", "Test"],
        series: [
          { name: "Start", values: ["2026-01-01", "2026-01-05", "2026-01-10"].map(day) },
          { name: "End", values: ["2026-01-04", "2026-01-09", "2026-01-15"].map(day) },
        ],
      },
    };
    expect(texts(cfg).filter((t) => /^(Other|Ann|Design|Build|Test)$/.test(t))).toEqual([
      "Ann",
      "Build",
      "Other",
      "Design",
      "Test",
    ]);
  });

  it("the name is the caller's own word for it", () => {
    const cfg: ChartConfig = {
      ...size,
      kind: "stacked",
      labels: { other: "Andet" },
      data: { categories: ["2025"], series: ["A", "andet", "B", "C"].map((name) => ({ name, values: [5] })) },
      otherBucket: { max: 2 },
    };
    expect(buildChart(cfg).desc).toContain("2 data series: A, Andet");
  });
});

it("a legend entry in a config is not drawn: only the layout adds one", () => {
  const data = { categories: ["a"], series: [{ name: "S", values: [1] }] };
  for (const kind of ["stacked", "line", "combo"] as const) {
    const decorations = { seriesLabels: true, legendAlso: [{ label: "EXTRA", color: "#000" }] };
    expect(texts({ ...size, kind, horizontal: kind === "stacked", data, decorations })).not.toContain("EXTRA");
  }
});

it("a box plot's summary rows are named without the bar that packs them", () => {
  const rows = ["Min | 2025", "Q1 | 2025", "Median | 2025", "Q3 | 2025", "Max | 2025"];
  const series = rows.map((name, i) => ({ name, values: [i + 1] }));
  const said = describeChart({ ...size, kind: "boxplot", data: { categories: ["a"], series } });
  expect(said).toContain("Min (2025)");
  expect(said).not.toContain("|");
});

const rowsOf = (...rows: [string, number, number, object?][]) =>
  rows.map(([name, a, b, more]) => ({ name, values: [a, b], ...more }));
const two = (series: object[], more: object): ChartConfig =>
  ({ ...size, kind: "stacked", data: { categories: ["2024", "2025"], series }, ...more }) as ChartConfig;

it("the bucket is the user's Other with more in it: its look, and the arrow that measures it", () => {
  const series = rowsOf(
    ["Hardware", 50, 60],
    ["Other", 45, 40, { color: "#888888", pattern: "dots" }],
    ["Services", 20, 22],
    ["Support", 10, 12],
  );
  const otherBucket = { max: 3 };
  const fills = buildChart(two(series, { otherBucket })).nodes.filter((n) => n.kind === "rect" && n.fill === "#888888");
  expect(fills.length).toBeGreaterThan(1);
  const cagr = { from: 0, to: 1, series: 1 };
  const said = texts(two(series, { kind: "clustered", otherBucket, decorations: { cagr } }));
  expect(said.join()).toContain("-5.5% p.a.");
});

it("each stack of a clustered stack is folded by itself, and its total stays its own", () => {
  const [a, b] = [{ stack: 0 }, { stack: 1 }];
  const series = rowsOf(
    ["A1", 50, 60, a],
    ["A2", 20, 25, a],
    ["A3", 5, 6, a],
    ["A4", 1, 1, a],
    ["B1", 40, 45, b],
    ["B2", 30, 33, b],
  );
  const totals = (cfg: ChartConfig) =>
    textsOf(buildChart(cfg)).flatMap((n) => (/^total-|stack-?total/.test(n.name ?? "") ? [n.text] : []));
  const whole = totals(two(series, { decorations: { totals: true } }));
  expect(whole.length).toBeGreaterThan(3);
  expect(totals(two(series, { otherBucket: { max: 2 }, decorations: { totals: true } }))).toEqual(whole);
});

it("a pie's Other slice has the colour given to that category", () => {
  const colors = [null, null, null, "#ff00ff"];
  const data = { categories: ["A", "B", "C", "Other"], series: [{ name: "S", values: [60, 20, 10, 10], colors }] };
  const slice = buildChart({ ...size, kind: "pie", data, pie: { breakout: [2] } }).nodes.find(
    (n) => n.name === "slice-other",
  );
  expect(slice).toMatchObject({ fill: "#ff00ff" });
});

it.each(["", "  ", null])("a Pareto's line has its name with labels.cumulative as %j", (cumulative) => {
  const data = { categories: ["a", "b"], series: [{ name: "S", values: [2, 1] }] };
  const cfg = { ...size, kind: "clustered", pareto: true, labels: { cumulative }, data } as unknown as ChartConfig;
  expect(buildChart(cfg).desc).toContain("Cumulative %");
});

it.each(["clustered", "stacked100"] as const)(
  "%s: stacks in the data, which it does not draw, make no second Other",
  (kind) => {
    const series = rowsOf(["A", 9, 9], ["B", 8, 8], ["C", 7, 7], ["D", 6, 6]).map((s, i) => ({ ...s, stack: i >> 1 }));
    expect(buildChart({ ...two(series, { otherBucket: { max: 2 } }), kind }).desc).toContain("2 data series: A, Other");
  },
);

it.each(["", "  ", null, 5, true, false])("the word for the rest given as %j", (other) => {
  const series = rowsOf(["A", 9, 9], ["B", 8, 8], ["C", 7, 7]);
  const cfg = two(series, { otherBucket: { max: 2 }, labels: { other } });
  const word = typeof other === "number" ? String(other) : "Other";
  expect(buildChart(cfg).desc).toContain(`2 data series: A, ${word}`);
});

it("a plan of thousands of owners is grouped in one pass over its rows", () => {
  // Each lane once went over every row again: 4096 owners took fourteen seconds, at every load and every Update.
  let reads = 0;
  const n = 1000;
  const categories = Array.from({ length: n }, (_, i) => `Task ${i} | Owner ${i}`);
  const values = categories.map((_, i) => i);
  const split = String.prototype.split;
  String.prototype.split = function (this: string, ...args: [string]) {
    if (/^Task \d+ \| Owner/.test(this)) reads++;
    return Reflect.apply(split, this, args) as string[];
  } as typeof split;
  try {
    const series = [
      { name: "Start", values },
      { name: "End", values: values.map((v) => v + 1) },
    ];
    buildChart({ ...size, kind: "gantt", gantt: { lanes: "owner" }, data: { categories, series } });
  } finally {
    String.prototype.split = split;
  }
  expect(reads).toBeGreaterThan(0);
  expect(reads).toBeLessThan(20 * n);
});
