import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { overlaps, tightBox, type Box } from "../src/core/collide";
import { drawsNothing, noMarksReason } from "../src/core/named-rows";
import type { LineNode, SceneNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

const build = (cfg: object): SceneNode[] => buildChart(cfg as ChartConfig).nodes;
const texts = (nodes: SceneNode[], name: RegExp) =>
  nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text && name.test(n.name ?? ""));
const ink = (t: TextNode): Box => {
  const b = tightBox(t);
  return { ...b, y: b.y + b.h * 0.18, h: b.h * 0.68 };
};
const rows = (all: Record<string, (number | null)[]>) =>
  Object.entries(all).map(([name, values]) => ({ name, values }));

describe("a line's point labels and the title of a low chart", () => {
  const names = ["Revenue EMEA", "Revenue APAC", "Revenue North America", "Operating cost", "Net margin", "Headcount"];
  it.each([200, 300, 400])("panels in one column, %i high: no label on a panel's name", (height) => {
    const nodes = build({
      kind: "line",
      width: 640,
      height,
      multiples: { columns: 1 },
      data: {
        categories: ["Jan", "Feb", "Mar", "Apr", "May", "Jun"],
        series: names.map((name, i) => ({ name, values: [20, 35, 69, 41, 55, 30].map((v) => v + i) })),
      },
    });
    const labels = texts(nodes, /^p\d+-label-/);
    expect(labels.length).toBeGreaterThan(20);
    const titles = texts(nodes, /^p\d+-title$/).map(ink);
    expect(labels.filter((l) => titles.some((t) => overlaps(t, ink(l)))).map((l) => l.text)).toEqual([]);
  });
  it("a chart with room keeps every label at its size", () => {
    const nodes = build({
      kind: "line",
      width: 480,
      height: 300,
      title: "Revenue over the years",
      data: { categories: ["A", "B", "C"], series: rows({ S: [30, 20, 10] }) },
    });
    expect(new Set(texts(nodes, /^label-/).map((l) => l.fontSize)).size).toBe(1);
    expect(texts(nodes, /^label-/)).toHaveLength(3);
  });
});

it("a panel too low for its axis numbers prints none under its foot, on the next panel's name", () => {
  const nodes = build({
    kind: "area",
    horizontal: true,
    width: 160,
    height: 120,
    style: { fontSize: 18 },
    multiples: { columns: 1 },
    decorations: { valueAxis: true },
    data: {
      categories: ["A", "B", "C"],
      series: Array.from({ length: 6 }, (_, i) => ({ name: `Series ${i}`, values: [10, 20, 30 + i] })),
    },
  });
  const titles = texts(nodes, /^p\d+-title$/).map(ink);
  expect(titles.length).toBeGreaterThan(1);
  expect(texts(nodes, /^p\d+-value-axis$/).filter((l) => titles.some((t) => overlaps(t, ink(l))))).toEqual([]);
});

describe("the numbers of value lines with little room under a cut", () => {
  it.each(["clustered", "stacked", "waterfall"])("keep off the axis: %s", (kind) => {
    const bad: string[] = [];
    for (const from of [50, 80, 100, 150])
      for (let a = 10; a < from; a += 6)
        for (const more of [4, 8, 12, 20]) {
          const nodes = build({
            kind,
            width: 480,
            height: 300,
            axisBreak: { from, to: 2000 },
            data: { categories: ["A", "B", "C", "D", "E"], series: rows({ S: [20, 40, 60, 2500, 30] }) },
            decorations: {
              valueAxis: true,
              totals: true,
              valueLines: [a, a + more].map((value) => ({ mode: "value", value })),
            },
          });
          const axis = nodes.find((n): n is LineNode => n.kind === "line" && n.name === "baseline")!.y1;
          for (const t of texts(nodes, /^value-line-label-/))
            if (ink(t).y < axis && ink(t).y + ink(t).h > axis) bad.push(`${from}: ${t.text}`);
        }
    expect(bad).toEqual([]);
  });
});

it("a difference caption with no clear place stands among the names, not on the bars", () => {
  const nodes = build({
    kind: "clustered",
    width: 480,
    height: 300,
    title: "Title",
    axisBreak: { from: 115, to: 300 },
    data: {
      categories: [
        "Q1",
        "Category 2",
        "Category 3",
        "Cat 4 long name",
        "Category 5",
        "Cat 6 long name",
        "Q7",
        "Q8",
        "Q9",
      ],
      series: rows({
        S1: [32, 46, 18, 20, 7, 38, 12, 594, 9],
        S2: [9, 5, 36, 32, 49, 43, 53, 59, 13],
        S3: [19, 21, 7, 21, 9, 12, 33, 30, 54],
      }),
    },
    decorations: { totals: true, seriesLabels: true, difference: { from: 6, to: 8, series: 0, percent: true } },
  });
  const [caption] = texts(nodes, /^diff-label$/);
  const at = ink(caption);
  expect(nodes.filter((n) => n.kind === "rect" && /^seg-/.test(n.name ?? "") && overlaps(at, n))).toEqual([]);
  expect(texts(nodes, /^category-/).filter((c) => overlaps(at, ink(c)))).toEqual([]);
});

it("a number on a thin bar steps beside its whisker", () => {
  const nodes = build({
    kind: "clustered",
    horizontal: true,
    width: 640,
    height: 360,
    data: {
      categories: ["C1", "C2", "C3", "C4"],
      series: rows({
        S1: [20000, 32000, 17000, 10000],
        S2: [57000, 23000, 21000, 36000],
        S3: [54000, 28000, 31000, 21000],
        Error: [52000, 28000, 14000, 14000],
      }),
    },
    decorations: { segmentLabels: true, totals: true },
  });
  const stems = nodes.filter((n): n is LineNode => n.kind === "line" && /^error-\d+$/.test(n.name ?? ""));
  expect(stems.length).toBe(4);
  const struck = texts(nodes, /^label-/).filter((t) => {
    const b = ink(t);
    return stems.some((l) => l.y1 > b.y && l.y1 < b.y + b.h && l.x1 < b.x + b.w && l.x2 > b.x);
  });
  expect(struck.map((t) => t.text)).toEqual([]);
});

describe("a chart with rows of the right names and nothing in them", () => {
  const cfg = (kind: string, all: Record<string, (number | null)[]>) =>
    ({
      kind,
      width: 480,
      height: 300,
      data: { categories: ["T1", "T2"], series: rows(all) },
    }) as unknown as ChartConfig;
  const nothing = (c: ChartConfig) => drawsNothing(buildChart(c), c);
  it.each([
    ["gantt", { Start: [null, null], End: [null, null] }],
    ["gantt", { Start: [46000, 46010], End: [null, null] }],
    ["gantt", { Milestone: [null, null] }],
    ["candlestick", { Open: [null, null], High: [null, null], Low: [null, null], Close: [null, null] }],
  ])("%s %j draws nothing, and has its rows", (kind, all) => {
    expect(nothing(cfg(kind, all))).toBe(true);
    expect(noMarksReason(cfg(kind, all))).toBeNull();
  });
  it("a task that has only its plan is a task, with its plan drawn", () => {
    const c = cfg("gantt", {
      Start: [46000, null],
      End: [46010, null],
      "Baseline start": [46000, 46010],
      "Baseline end": [46008, 46020],
    });
    expect(nothing(c)).toBe(false);
    const names = buildChart(c).nodes.map((n) => n.name);
    expect(names).toContain("gantt-baseline-1");
    expect(names).not.toContain("section-1");
  });
});
