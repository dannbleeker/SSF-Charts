// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { partsCut, valuesPastCategories } from "../src/core/config-parts";
import { buildKpiTile } from "../src/core/elements";
import { niceEnds } from "../src/core/format";
import { drawsNothing, noMarksReason } from "../src/core/named-rows";
import type { ChartConfig, ChartData } from "../src/core/types";
import { cellText } from "../src/excel/cell-text";
import { configTagValue } from "../src/render/chart-tags";
import { rescaleCharts } from "../src/taskpane/same-scale";
import { dataToSheet } from "../src/taskpane/sheet-model";
import { chartClipNotes, clipChartData } from "../src/taskpane/sheet-budget";
import { valueExtent } from "../src/core/chart";
import type { EditTarget } from "../src/render/powerpoint";

const clipNotes = (data: ChartData) => chartClipNotes(data, dataToSheet(data).cells);

const cfgOf = (kind: string, series: { name: string; values: unknown[] }[], extra = {}) =>
  ({
    kind,
    width: 480,
    height: 300,
    ...extra,
    data: { categories: series[0].values.slice(0, 3).map((_, i) => `C${i + 1}`), series },
  }) as unknown as ChartConfig;

describe("the ends of a scale several charts share", () => {
  it.each([
    [-23, 137],
    [-20, 80],
    [0, 99],
    [-3, 40],
    [55, 140],
  ])("%d to %d stand on or outside the values and hold still", (lo, hi) => {
    const e = niceEnds(lo, hi);
    expect(e.min).toBeLessThanOrEqual(lo);
    expect(e.max).toBeGreaterThanOrEqual(hi);
    expect(niceEnds(e.min, e.max)).toEqual(e);
  });

  it("are labelled in every panel of small multiples", () => {
    const { nodes } = buildChart(
      cfgOf(
        "clustered",
        [
          { name: "X", values: [10, 20, 30] },
          { name: "Y", values: [137, -23, 80] },
        ],
        { multiples: true, decorations: { valueAxis: true } },
      ),
    );
    expect(nodes.filter((n) => /^p\d+-title$/.test(n.name ?? ""))).toHaveLength(2);
    const texts = nodes.flatMap((n) => (n.kind === "text" ? [n.text] : []));
    expect(texts).toContain("150");
    expect(texts.some((t) => /^[-−]50$/.test(t))).toBe(true);
  });

  const rescaled = (cfgs: ChartConfig[]) =>
    rescaleCharts(cfgs.map((cfg) => ({ target: {} as EditTarget, cfg, extent: valueExtent(cfg)! }))).rescaled.map(
      (r) => r.cfg.scale!,
    );

  it("are the same minimum too for two box plots over zero", () => {
    const five = (rows: number[]) =>
      cfgOf(
        "boxplot",
        ["Min", "Q1", "Median", "Q3", "Max"].map((name, i) => ({ name, values: [rows[i]] })),
      );
    const [a, b] = rescaled([five([55, 60, 70, 80, 95]), five([70, 90, 100, 120, 140])]);
    expect(a.min).toBeGreaterThan(0);
    expect(a.min).toBeLessThanOrEqual(55);
    expect([b.min, b.max]).toEqual([a.min, a.max]);
  });
  it("start at zero for columns, with nothing written", () => {
    const [a] = rescaled([
      cfgOf("clustered", [{ name: "S", values: [10, 20, 30] }]),
      cfgOf("clustered", [{ name: "S", values: [10, 20, 95] }]),
    ]);
    expect(a.min).toBeUndefined();
    expect(a.max).toBe(100);
  });
});

describe("a chart whose rows go by name", () => {
  const rows = (names: string[]) =>
    cfgOf(
      "candlestick",
      names.map((name) => ({ name, values: [3, 4, 5] })),
    );
  it("says so when a candlestick lacks one", () => {
    const cfg = rows(["Open", "High", "Last"]);
    expect(noMarksReason(cfg)).toBe("needs-price-rows");
    const plain = rows(["A", "B", "C", "D"]);
    expect(drawsNothing(buildChart(plain), plain)).toBe(true);
  });
  it("says nothing when they are all there", () => {
    const cfg = rows(["Open", "High", "Low", "Close"]);
    expect(noMarksReason(cfg)).toBeNull();
    expect(drawsNothing(buildChart(cfg), cfg)).toBe(false);
  });
});

describe("what a config holds and a chart does not draw", () => {
  const data = { categories: ["A", "B"], series: [{ name: "S", values: [1, 2, 3] }] } as unknown as ChartData;
  it("values past the last category are named", () => {
    expect(valuesPastCategories(data)).toEqual([{ name: "S", given: 3 }]);
    expect(clipNotes(clipChartData(data))[0][0]).toMatch(/past the last category/);
  });
  it("blanks there are nothing lost", () => {
    const blank = { categories: ["A"], series: [{ name: "S", values: [1, null, null] }] } as unknown as ChartData;
    expect(valuesPastCategories(blank)).toEqual([]);
  });
  it("long lists outside the decorations are named, and entries never read are not counted", () => {
    const many = Array.from({ length: 300 }, (_, i) => i);
    const cfg = {
      ...cfgOf("waterfall", [{ name: "S", values: [1, 2, 3] }]),
      waterfall: { totalIndices: many, detailGroups: [{ indices: many }] },
      pie: { explode: many },
      decorations: { callouts: many.map(() => null) },
    } as unknown as ChartConfig;
    expect(partsCut(cfg).map((p) => p.part)).toEqual(["totalIndices", "indices", "explode"]);
  });
});

it("a config that opens more lists than any chart is not parsed", () => {
  const text = `{"kind":"line","pad":[${"{},".repeat(600_000)}0]}`;
  expect(configTagValue({ isNullObject: false, value: text })).toBe("{}");
});

it("a month and two-digit year header keeps its month", () => {
  const how = { label: true, date1904: false };
  expect(cellText(46023, "mmm yy", "Jan 26", how)).toBe("Jan-26");
  expect(cellText(46023, "mmm-yy", "Jan-26", how)).toBe("Jan-26");
});

describe("a KPI change in a currency no list holds", () => {
  const angle = (delta: string) => {
    const head = buildKpiTile({ value: "1", delta }).nodes.find((n) => n.kind === "arrowhead");
    return head?.kind === "arrowhead" ? Math.sign(head.angle) : 0;
  };
  it.each(["-R 3,00", "-FCFA 3", "-F CFA 3", "-CFPF 3", "-Cg. 3"])("%s falls", (d) => expect(angle(d)).toBe(1));
  it("+FCFA 3 rises", () => expect(angle("+FCFA 3")).toBe(-1));
  it.each(["- Q3 vs 2", "— Q3 vs Q2"])("%s is none", (d) => expect(angle(d)).toBe(0));
});

it("a negative whisker length is the default one", () => {
  const cfg = (iqrMultiplier?: number) =>
    cfgOf(
      "boxplot",
      Array.from({ length: 12 }, (_, i) => ({ name: `${i}`, values: [i === 11 ? 60 : 10 + i] })),
      {
        boxplot: { mode: "raw", iqrMultiplier },
      },
    );
  expect(buildChart(cfg(-1)).nodes).toEqual(buildChart(cfg()).nodes);
});
