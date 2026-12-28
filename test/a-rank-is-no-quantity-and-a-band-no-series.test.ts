import { describe, expect, it } from "vitest";
import { buildChart, valueExtent } from "../src/core/chart";
import { buildKpiTile } from "../src/core/elements";
import { readNumberText } from "../src/taskpane/cell-number";
import type { ChartConfig } from "../src/core/types";

const chart = (
  kind: ChartConfig["kind"],
  series: Record<string, (number | null)[]>,
  more: Partial<ChartConfig> = {},
): ChartConfig => ({
  kind,
  width: 480,
  height: 300,
  data: {
    categories: Object.values(series)[0].map((_, i) => `C${i}`),
    series: Object.entries(series).map(([name, values]) => ({ name, values })),
  },
  ...more,
});
const texts = (cfg: ChartConfig, name = /./) =>
  buildChart(cfg).nodes.flatMap((n) => (n.kind === "text" && name.test(n.name ?? "") ? [n.text] : []));

describe("the band rows of a line chart", () => {
  const rows = { "Band low": [10, 20, 25], Actual: [20, 30, 40], "Band high": [30, 40, 48] };
  for (const option of ["slope", "bump", "sparkline"] as const)
    it(`are no series of a ${option} chart, which draws what it does without them`, () => {
      const decorations = { [option]: true };
      const drawn = texts(chart("line", rows, { decorations }));
      expect(drawn).toEqual(texts(chart("line", { Actual: rows.Actual }, { decorations })));
      expect(drawn.join()).toContain("Actual");
    });

  it("still count in the index an arrow names its series by", () => {
    const cfg = chart("line", rows, { decorations: { slope: true, difference: { from: 0, to: 2, series: 1 } } });
    expect(texts(cfg, /^diff-label/)).toEqual(["+100%"]);
  });
});

describe("the arrows of a bump chart", () => {
  const ranks = { A: [1, 2, 3], B: [2, 1, 1], C: [3, 3, 2] };
  it("name the two ranks, and no growth rate", () => {
    const cfg = chart("line", ranks, {
      decorations: { bump: true, difference: { from: 0, to: 2 }, cagr: { from: 0, to: 2 } },
    });
    expect(texts(cfg, /^diff-label/)).toEqual(["1 → 3"]);
    expect(texts(cfg, /^cagr-label/)).toEqual(["CAGR n/a"]);
  });
});

it("a difference between equal values points nowhere", () => {
  const heads = (last: number) =>
    buildChart(chart("stacked", { A: [5, 7, last] }, { decorations: { difference: { from: 0, to: 2 } } })).nodes.filter(
      (n) => n.name === "diff-head",
    ).length;
  expect([heads(5), heads(6)]).toEqual([0, 1]);
});

it("the median of whole observations keeps its fraction beside larger ones", () => {
  const cfg = chart("boxplot", { a: [2, 20], b: [3, 30], c: [null, 40] });
  expect(texts(cfg, /^median-label/)).toEqual(["2.5", "30"]);
});

it("pareto is read on columns only", () => {
  const rows = { A: [3, 2], B: [1, 4] };
  for (const kind of ["pie", "stacked", "line"] as const)
    expect(texts(chart(kind, rows, { pareto: true }))).toEqual(texts(chart(kind, rows)));
  expect(texts(chart("clustered", rows, { pareto: true })).join()).toContain("Cumulative");
});

describe("a value line or a band spelled another way", () => {
  const at = (line: unknown, more: Partial<ChartConfig> = {}): ChartConfig =>
    chart("clustered", { D: [30, 20, 10] }, { ...more, decorations: { valueLines: [line] } as never });
  it("is the line it is drawn as, everywhere", () => {
    const full = at({ mode: "value", value: 90 }, { pareto: true });
    for (const line of [{ value: 90 }, { mode: "Value", value: 90 }]) {
      expect(buildChart(at(line, { pareto: true })).nodes).toEqual(buildChart(full).nodes);
      expect(valueExtent(at(line))).toEqual(valueExtent(at({ mode: "value", value: 90 })));
    }
    for (const mode of ["Mean", " average "])
      expect(buildChart(at({ mode })).nodes).toEqual(buildChart(at({ mode: "mean" })).nodes);
  });

  it("is a band over the axis it names, else over the values", () => {
    const band = (axis?: string) =>
      buildChart(
        chart("clustered", { D: [30, 20, 10] }, { decorations: { bands: [{ axis, from: 1, to: 2 }] } as never }),
      ).nodes;
    expect(band("X")).toEqual(band("x"));
    expect(band()).toEqual(band("y"));
  });
});

describe("a dash after a number", () => {
  const read = (text: string) => {
    const n = readNumberText(text);
    return n && n.sign * Number(n.core.replace(",", "."));
  };
  it("stands for the decimals of a price, once or twice, and for nothing else", () => {
    for (const text of ["12.-", "12.--", "CHF 12.--", "12,--", "12.– €", "12.—"]) expect(read(text), text).toBe(12);
    expect(read("-12.--")).toBe(-12);
    for (const text of ["12.-5", "3.–5", "10.–12", "12.- 5", "12.---"]) expect(read(text), text).toBeNull();
  });

  it("is a fall on a KPI tile where the datasheet reads a negative", () => {
    const down = (delta: string) => JSON.stringify(buildKpiTile({ value: "5", delta })).includes("(down)");
    for (const delta of [
      "1'234-",
      "1’234.50-",
      "1 234-",
      "1 234,50-",
      "1.234,5 -",
      "3-",
      "1.234- DKK",
      "1 234-€",
      "3- kr.",
    ])
      expect(down(delta), delta).toBe(true);
    for (const delta of ["12.-", "12.--", "12.- kr.", "3-pack", "2024 - 25", "3"])
      expect(down(delta), delta).toBe(false);
  });

  it("costs nothing on a long text", () => {
    const hostile = ["1 ".repeat(100_000), "1.-".repeat(70_000), "1'234".repeat(40_000), "1 234 ".repeat(33_000)];
    const start = performance.now();
    for (const text of hostile) {
      readNumberText(text);
      buildKpiTile({ value: "5", delta: text });
    }
    expect(performance.now() - start).toBeLessThan(2000);
  });
});
