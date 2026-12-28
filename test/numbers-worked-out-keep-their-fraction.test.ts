import { describe, expect, it } from "vitest";
import { buildChart, valueExtent } from "../src/core/chart";
import { buildKpiTile } from "../src/core/elements";
import { readNumberText } from "../src/taskpane/cell-number";
import type { ChartConfig } from "../src/core/types";

/**
 * On automatic decimals a chart of whole values prints none. A number the chart works out from them is not in the list the format
 * is read from, and may have a fraction: it was printed rounded, so a median of 2.5 read "3".
 */
const chart = (
  kind: ChartConfig["kind"],
  series: Record<string, number[]>,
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
const texts = (cfg: ChartConfig, name: RegExp) =>
  buildChart(cfg).nodes.flatMap((n) => (n.kind === "text" && name.test(n.name ?? "") ? [n.text] : []));

describe("a number worked out from whole ones", () => {
  it("is the median it is, from observations and from summary rows", () => {
    const raw = chart("boxplot", { a: [1, 3], b: [2, 4], c: [3, 5], d: [4, 7] });
    expect(texts(raw, /^median-label/)).toEqual(["2.5", "4.5"]);
    const summary = chart("boxplot", { Min: [1], Q1: [2], Median: [2.5], Q3: [3], Max: [5] });
    expect(texts(summary, /^median-label/)).toEqual(["2.5"]);
  });

  it("is the tick it is, on a butterfly of ones", () => {
    const ticks = texts(chart("butterfly", { L: [1, 1], R: [1, 1] }, { decorations: { valueAxis: true } }), /tick/);
    expect(new Set(ticks).size).toBeGreaterThan(2);
    for (const t of ticks) expect(["0", "0.5", "1", "0.0", "1.0"]).toContain(t);
  });

  it("is written as the bars beside it: the gap to a target", () => {
    const cfg = chart("waterfall", { D: [3.5, 0.5, 0], Target: [NaN, NaN, 5] });
    cfg.data.series[1].values = [null, null, 5];
    const said = buildChart(cfg).nodes.flatMap((n) => (n.kind === "text" && /gap/i.test(n.text) ? [n.text] : []));
    expect(said).toEqual(["Gap +1.0"]);
  });

  it.each([
    [
      [2.5, 3.5, 4.5],
      [3, 6.4, 11],
      ["+0.5", "+0.4", "+0.5"],
    ],
    [
      [2.5, 3.5, 4.5],
      [3, null, 100],
      ["+0.5", "+89.5"],
    ],
    [
      [40, 30.2, 20],
      [40.3, 70, null],
      ["+0.30", "-0.20"],
    ],
    [
      [40, 30, 20],
      [40.3, null, 95],
      ["+0.30", "+5"],
    ],
  ])("one large target takes no decimals from the other gaps: %j to %j", (bars, targets, gaps) => {
    const cfg = chart("waterfall", { D: bars, Target: bars });
    cfg.data.series[1].values = targets;
    const said = buildChart(cfg).nodes.flatMap((n) =>
      n.kind === "text" && /^target-gap-label/.test(n.name ?? "") ? [n.text] : [],
    );
    expect(said.map((t) => t.replace(/^Gap /, ""))).toEqual(gaps);
  });

  it("is written as the next point's: the coordinates of a scatter", () => {
    const cfg = chart("scatter", { X: [3, 3.5], Y: [4, 4] }, { decorations: { labelContent: ["value"] } });
    const said = buildChart(cfg).nodes.flatMap((n) => (n.kind === "text" && n.text.startsWith("(") ? [n.text] : []));
    expect(said.sort()).toEqual(["(3.0, 4)", "(3.5, 4)"]);
  });
});

it("a Pareto with a value line over its total makes room for the line", () => {
  const cfg = chart("clustered", { D: [30, 20, 10] }, { pareto: true });
  const lineAt = (value: number) => {
    const scene = buildChart({ ...cfg, decorations: { valueLines: [{ mode: "value", value }] } });
    const line = scene.nodes.find((n) => n.kind === "line" && /^value-line/.test(n.name ?? ""));
    return line?.kind === "line" ? line.y1 : NaN;
  };
  const first = buildChart({ ...cfg, decorations: { valueLines: [{ mode: "value", value: 80 }] } });
  const bar = first.nodes.find((n) => n.name === "seg-0-0");
  // 80 stands 80/30 as high over the axis as the bar of 30.
  if (bar?.kind !== "rect") throw new Error("no bar");
  expect((bar.y + bar.h - lineAt(80)) / bar.h).toBeCloseTo(80 / 30, 1);
});

it("a combo on a base nobody knows is measured as the stacked columns it is drawn as", () => {
  const cfg = chart("combo", { a: [10, 20], b: [30, 40], l: [3, 4] });
  cfg.data.series[2].type = "line";
  const as = (columns: string) => valueExtent({ ...cfg, combo: { columns } as unknown as ChartConfig["combo"] });
  for (const word of ["Stacked", "pie", "combo", "boxplot"]) expect(as(word), word).toEqual(as("stacked"));
});

it("clustered columns are written in the precision of their values, not of a sum nobody prints", () => {
  const cfg = chart("clustered", { x: [3.5, 8], y: [4.5, 6.5] });
  expect(texts(cfg, /^label/).sort()).toEqual(["3.5", "4.5", "6.5", "8.0"]);
});

it("panels with a fraction in the data keep round ticks without a decimal, as the whole chart does", () => {
  const cfg = chart("line", { x: [3, 8], y: [4.5, 6] }, { decorations: { valueAxis: true } });
  const ticks = (c: ChartConfig) => texts(c, /tick|axis/).filter((t) => /^[\d.]+$/.test(t));
  const panels = ticks({ ...cfg, multiples: {} });
  expect(panels.length).toBeGreaterThan(2);
  expect(panels.filter((t) => t.includes("."))).toEqual([]);
});

describe("the dash of a price", () => {
  it("is no minus in a cell", () => {
    for (const [cell, core] of [
      ["CHF 12.-", "12.0"],
      ["50,–", "50,0"],
      ["1.234,-", "1.234,0"],
    ])
      // prettier-ignore
      expect(readNumberText(cell), cell).toMatchObject({ sign: 1, core });
    expect(readNumberText("12-")).toMatchObject({ sign: -1, core: "12" });
  });

  it("is no fall on a KPI tile", () => {
    const down = (delta: string) => JSON.stringify(buildKpiTile({ value: "1", label: "x", delta })).includes("(down)");
    expect(["€ 50,-", "CHF 12.-", "Fr. 20.–"].filter(down)).toEqual([]);
    expect(down("€ 50-")).toBe(true);
  });
});
