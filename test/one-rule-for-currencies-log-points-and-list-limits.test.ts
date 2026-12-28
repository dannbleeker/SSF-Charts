import { describe, expect, it } from "vitest";
import { MAX_PALETTE_COLOURS } from "../src/core/authored-style";
import { buildChart } from "../src/core/chart";
import { partsCut } from "../src/core/config-parts";
import { ANY_CASE_WORDS, AS_WRITTEN_WORDS } from "../src/core/currency-codes";
import { buildKpiTile } from "../src/core/elements";
import { MAX_CATEGORIES } from "../src/core/node-estimate";
import type { ChartConfig } from "../src/core/types";

const named = (cfg: unknown) => buildChart(cfg as ChartConfig).nodes;

describe("a KPI change", () => {
  const falls = (delta: string) => {
    const head = buildKpiTile({ value: "1", delta }).nodes.find((n) => n.kind === "arrowhead");
    return head?.kind === "arrowhead" && head.angle > 0;
  };
  it.each([...ANY_CASE_WORDS, ...AS_WRITTEN_WORDS])("with %s before it is read as in the datasheet", (word) => {
    expect(falls(`${word} -5`)).toBe(true);
    expect(falls(`${word} (5)`)).toBe(true);
  });
  it.each(["LTM (12 months)", "YTD (3 of 9)"])("%s is none", (delta) => expect(falls(delta)).toBe(false));
});

describe("a point of zero or less on a logarithmic axis", () => {
  const cfg = (type: string, extra = {}) => ({
    kind: "combo",
    combo: { columns: "clustered" },
    logScale: true,
    width: 480,
    height: 300,
    ...extra,
    data: {
      categories: ["A", "B", "C", "D"],
      series: [
        { name: "C", values: [10, 100, 1000, 10000] },
        { name: "L", type, values: [5, 0, 50, 500] },
      ],
    },
    decorations: { segmentLabels: true, callouts: [{ index: 1, series: 1, text: "here" }] },
  });
  it.each(["line", "marker"])("is a gap in a combo's %s", (type) => {
    const nodes = named(cfg(type));
    const marks = nodes.filter((n) => /^combo-(?:marker|label)-0-1$/.test(n.name ?? ""));
    expect(marks).toHaveLength(0);
    expect(nodes.some((n) => /^combo-marker-0-2$/.test(n.name ?? ""))).toBe(true);
  });
  it("stays on an axis of the line's own", () => {
    const nodes = named(cfg("line", { secondaryAxis: true }));
    expect(nodes.some((n) => n.name === "combo-marker-0-1")).toBe(true);
  });
});

it("numbers a line with nothing over zero as one without the log setting", () => {
  const texts = (logScale: boolean) =>
    named({
      kind: "line",
      logScale,
      data: { categories: ["A", "B", "C"], series: [{ name: "S", values: [-1.5, -300, -2.5] }] },
      decorations: { segmentLabels: true },
    }).flatMap((n) => (n.kind === "text" ? [n.text] : []));
  expect(texts(true)).toEqual(texts(false));
});

it.each(["\u200b", "\u2063", "\ufe0f", "\u061c", "\u2800"])(
  "draws no title of an invisible character (%j)",
  (title) => {
    const nodes = named({
      kind: "stacked",
      title,
      data: { categories: ["A"], series: [{ name: "S", values: [1] }] },
    });
    expect(nodes.some((n) => n.name === "title")).toBe(false);
  },
);

it("prints a value line of 0.5 as it was typed", () => {
  const texts = named({
    kind: "clustered",
    data: { categories: ["A", "B", "C"], series: [{ name: "S", values: [1, 2, 3] }] },
    decorations: {
      valueLines: [
        { mode: "value", value: 0.5 },
        { mode: "value", value: 0.0004 },
      ],
    },
  }).flatMap((n) => (n.kind === "text" && n.name?.startsWith("value-line-label") ? [n.text] : []));
  expect(texts).toEqual(["0.5", "0.0004"]);
});

it("keeps a difference caption off the lines of a broken axis", () => {
  const nodes = named({
    kind: "clustered",
    width: 400,
    height: 250,
    style: { fontSize: 10 },
    data: { categories: ["A", "B", "C", "D"], series: [{ name: "S", values: [100, 200, 280, 3000] }] },
    axisBreak: { from: 500, to: 2500 },
    decorations: { valueAxis: true, segmentLabels: true, totals: true, difference: { from: 0, to: 3 } },
  });
  const cut = nodes.find((n) => n.name === "axis-break");
  const said = nodes.find((n) => n.name === "diff-label");
  if (cut?.kind !== "rect" || said?.kind !== "text") throw new Error("not drawn");
  const middle = said.y + said.h / 2;
  expect(middle + 4 < cut.y - 2 || middle - 4 > cut.y + cut.h + 2).toBe(true);
});

it("names every list of a config that holds more than is drawn", () => {
  const many = (n: number) => Array.from({ length: n }, () => ({}));
  const cfg = {
    data: { categories: many(4097), series: many(256) },
    decorations: { callouts: many(300), bands: many(3) },
  };
  expect(partsCut(cfg as unknown as ChartConfig)).toEqual([
    { part: "categories", given: 4097, drawn: 4096 },
    { part: "callouts", given: 300, drawn: 256 },
  ]);
});

it("looks at no more palette colours than a chart paints", () => {
  expect(MAX_PALETTE_COLOURS).toBe(MAX_CATEGORIES);
  let read = 0;
  const palette = new Proxy(new Array(50_000).fill("#336699"), {
    get: (list, key) => {
      if (typeof key === "string" && /^\d+$/.test(key)) read++;
      return Reflect.get(list, key) as unknown;
    },
  });
  named({ kind: "clustered", data: { categories: ["A"], series: [{ name: "S", values: [1] }] }, style: { palette } });
  expect(read).toBeLessThan(20_000);
});

it("builds a long waterfall with targets in time that grows with its bars", () => {
  const cost = (n: number) => {
    const categories = Array.from({ length: n }, (_, i) => `c${i}`);
    const series = [
      ...Array.from({ length: 6 }, (_, s) => ({ name: `S${s}`, values: categories.map((_, i) => (i % 7) - 2) })),
      { name: "Target", values: categories.map((_, i) => i % 50) },
    ];
    const at = performance.now();
    named({ kind: "waterfall", width: 900, height: 500, data: { categories, series } });
    return performance.now() - at;
  };
  cost(500);
  expect(cost(4000) / Math.max(20, cost(1000))).toBeLessThan(9);
}, 60000);
