// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { CHART_KINDS, sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";
import { dataToSheet } from "../src/taskpane/sheet-model";
import { shiftIndexFields } from "../src/taskpane/index-shift";
import { nudgeAxes } from "../src/taskpane/nudge-names";
import { state } from "../src/taskpane/pane-state";

// A label nudge is keyed on the node's name, and the same name shape counts different things in different
// kinds (a scatter's `legend-N` is a group, a waffle's is a category). The oracle is the engine itself: put an
// EMPTY category or series at the front of the data, and the node a nudge on name N must follow is the one
// that now says what N said before. An empty one changes no total, share or percentage, only the numbering.

const textNodes = (cfg: ChartConfig) =>
  new Map(
    (buildChart(cfg).nodes as { kind: string; name?: string; text?: string }[])
      .filter((n) => n.kind === "text" && n.name)
      .map((n) => [n.name!, n.text] as const),
  );

const clone = <T>(v: T): T => JSON.parse(JSON.stringify(v));
const decorated = (kind: ChartConfig["kind"]): ChartConfig => {
  const cfg = clone(sampleConfig(kind));
  cfg.decorations = { ...cfg.decorations, segmentLabels: true, totals: true, seriesLabels: true };
  return cfg;
};
/** The decorations that write numbered texts of their own. */
const DECORATED: Record<string, ChartConfig["decorations"]> = {
  slope: { slope: true },
  sparkline: { sparkline: true },
  "callouts and lines": {
    callouts: [
      { category: 0, text: "one" },
      { category: 1, text: "two" },
    ],
    valueLines: [{ value: 5, label: "goal" }],
    bands: [{ axis: "y", from: 1, to: 3, label: "band" }],
    segmentLabels: true,
    totals: true,
    seriesLabels: true,
    valueAxis: true,
  },
  arrows: { cagr: { from: 0, to: 1 }, difference: { from: 0, to: 1 }, variance: { actual: 0, reference: 1 } },
} as never;

const withCategoryFirst = (cfg: ChartConfig): ChartConfig => {
  const out = clone(cfg);
  out.data.categories.unshift("Zed");
  // A scatter point needs both of its coordinates: a blank row is no point, which is what a grid's new column is.
  const blank = out.kind === "scatter" || out.kind === "bubble" ? null : 0;
  for (const s of out.data.series) s.values.unshift(blank as number);
  if (out.pie?.breakout) out.pie.breakout = out.pie.breakout.map((i) => i + 1);
  // The waterfall's total rows are a list of indices, which an insert in front moves like the rest.
  if (out.waterfall?.totalIndices) out.waterfall.totalIndices = out.waterfall.totalIndices.map((i) => i + 1);
  return out;
};
const withSeriesFirst = (cfg: ChartConfig): ChartConfig => {
  const out = clone(cfg);
  out.data.series.unshift({ name: "Zser", values: out.data.categories.map(() => 0) });
  // `split` counts the series on the butterfly's left flank, so a series in front of it joins the flank.
  if (out.kind === "butterfly") out.butterfly = { ...out.butterfly, split: (out.butterfly?.split ?? 1) + 1 };
  return out;
};

/** The same words: a label that fits a narrower column is clipped with an ellipsis, a first legend entry gains its share. */
const sameText = (a: string | undefined, b: string | undefined) => {
  if (a === undefined || b === undefined) return a === b;
  const stem = (t: string) => t.replace(/…$/, "").trim();
  return stem(a).startsWith(stem(b).slice(0, 8)) || stem(b).startsWith(stem(a).slice(0, 8));
};

/** Every named text node of `before` that has a name shape the shift knows, followed to where the shift sends it. */
function followed(before: ChartConfig, after: ChartConfig, kind: string, edit: "category-insert" | "series-insert") {
  const was = textNodes(before);
  const now = textNodes(after);
  const bad: string[] = [];
  const checked: string[] = [];
  for (const [name, text] of was) {
    state.kind = before.kind;
    state.sheet = dataToSheet(before.data);
    // A name counted by something else is not moved, so there is no node it should follow.
    const axes = nudgeAxes(before.kind, name);
    if (!axes || axes.every((a) => a === null)) continue;
    state.extras.labelOffsets = { [name]: { dx: 1, dy: 1 } } as never;
    shiftIndexFields({ kind: edit, index: 0 });
    const moved = Object.keys(state.extras.labelOffsets ?? {})[0];
    checked.push(name);
    if (moved === undefined || !sameText(now.get(moved), text))
      bad.push(`${kind}: ${name} -> ${moved} says ${JSON.stringify(now.get(moved))}, was ${JSON.stringify(text)}`);
  }
  return { bad, checked };
}

describe("a label nudge follows the node it was set on when a category or series is inserted in front", () => {
  const kinds = CHART_KINDS.map((k) => k.kind);
  it.each(kinds)("%s: category insert", (kind) => {
    const cfg = decorated(kind);
    const { bad } = followed(cfg, withCategoryFirst(cfg), kind, "category-insert");
    expect(bad).toEqual([]);
  });
  // The kinds whose rows are series that name what they draw; a pie, a funnel, a cascade or a sunburst draws the first
  // row only, and scatter, boxplot, gantt, violin and candlestick give each row a meaning of its own (x, y, min, start...).
  const seriesKinds = [
    "stacked",
    "clustered",
    "stacked100",
    "mekko",
    "line",
    "area",
    "butterfly",
    "combo",
    "radar",
    "tilemap",
    "heatmap",
  ];
  it.each(kinds.filter((k) => seriesKinds.includes(k)))("%s: series insert", (kind) => {
    const cfg = decorated(kind);
    const { bad } = followed(cfg, withSeriesFirst(cfg), kind, "series-insert");
    expect(bad).toEqual([]);
  });
  it("a stacked waterfall's segment label follows its category and its series", () => {
    const cfg = decorated("waterfall");
    cfg.data.series.push({ name: "y", values: cfg.data.categories.map(() => 2) });
    cfg.waterfall = { ...cfg.waterfall, stacked: true } as never;
    const names = [...textNodes(cfg).keys()].filter((n) => /^label-\d+-s\d+$/.test(n));
    expect(names.length).toBeGreaterThan(0);
    for (const [edit, after] of [
      ["category-insert", withCategoryFirst(cfg)],
      ["series-insert", withSeriesFirst(cfg)],
    ] as const) {
      const r = followed(cfg, after, "waterfall-stacked", edit);
      expect(r.bad).toEqual([]);
      // Every segment label was followed, none skipped as a shape the shift does not know.
      expect(r.checked).toEqual(expect.arrayContaining(names));
    }
  });

  const nudged = (kind: ChartConfig["kind"], key: string, edit: "category-insert" | "series-insert") => {
    state.kind = kind;
    state.extras.labelOffsets = { [key]: { dx: 1, dy: 1 } } as never;
    shiftIndexFields({ kind: edit, index: 0 });
    return Object.keys(state.extras.labelOffsets ?? {});
  };
  it("label-2-s1 of a stacked waterfall moves with label-2 on a category insert at 0", () => {
    expect(nudged("waterfall", "label-2", "category-insert")).toEqual(["label-3"]);
    expect(nudged("waterfall", "label-2-s1", "category-insert")).toEqual(["label-3-s1"]);
    expect(nudged("waterfall", "label-2-s1", "series-insert")).toEqual(["label-2-s2"]);
  });
  it("a scatter's, a bubble's and a boxplot's legend names a GROUP, which a series edit does not move", () => {
    for (const kind of ["scatter", "bubble", "boxplot"] as const) {
      expect(nudged(kind, "legend-1", "series-insert")).toEqual(["legend-1"]);
      expect(nudged(kind, "legend-1", "category-insert")).toEqual(["legend-1"]);
    }
    // ...while a column chart's legend entry is a series.
    expect(nudged("stacked", "legend-1", "series-insert")).toEqual(["legend-2"]);
    expect(nudged("stacked", "legend-1", "category-insert")).toEqual(["legend-1"]);
  });
  it("a waffle's legend entry is a CATEGORY", () => {
    expect(nudged("waffle", "legend-label-1", "category-insert")).toEqual(["legend-label-2"]);
    expect(nudged("waffle", "legend-chip-1", "category-insert")).toEqual(["legend-chip-2"]);
    expect(nudged("waffle", "legend-label-1", "series-insert")).toEqual(["legend-label-1"]);
  });
  it("a sunburst's label number is its datasheet row", () => {
    expect(nudged("sunburst", "label-3", "category-insert")).toEqual(["label-4"]);
  });

  // The shapes below were not known to the shift: each is followed on the variants of the chart that emit it.
  it("a line chart's bump labels follow their series, a pie's breakout labels their category", () => {
    const bump = { ...decorated("line"), decorations: { ...decorated("line").decorations, bump: true } };
    expect([...textNodes(bump).keys()].some((n) => /^bump-label-l-\d+$/.test(n))).toBe(true);
    expect(followed(bump, withCategoryFirst(bump), "bump", "category-insert").bad).toEqual([]);
    expect(followed(bump, withSeriesFirst(bump), "bump", "series-insert").bad).toEqual([]);
    expect(nudged("line", "bump-label-l-1", "series-insert")).toEqual(["bump-label-l-2"]);
    expect(nudged("line", "bump-label-r-1", "category-insert")).toEqual(["bump-label-r-1"]);
    const pie = { ...decorated("pie"), pie: { breakout: [1, 2] } } as ChartConfig;
    expect([...textNodes(pie).keys()].some((n) => /^breakout-label-\d+$/.test(n))).toBe(true);
    const r = followed(pie, withCategoryFirst(pie), "pie-breakout", "category-insert");
    expect(r.bad).toEqual([]);
    expect(r.checked.filter((n) => n.startsWith("breakout-label-")).length).toBeGreaterThan(0);
  });
  it("a slope chart's names follow their series", () => {
    const slope = { ...decorated("line"), decorations: { slope: true } } as ChartConfig;
    const names = [...textNodes(slope).keys()].filter((n) => /^slope-(left|right)-\d+$/.test(n));
    expect(names.length).toBeGreaterThan(1);
    const r = followed(slope, withSeriesFirst(slope), "slope", "series-insert");
    expect(r.bad).toEqual([]);
    expect(r.checked).toEqual(expect.arrayContaining(names));
  });
  it("a callout's nudge follows it when the one before it goes with its column", () => {
    state.kind = "stacked";
    state.decorations.callouts = [0, 1, 2].map((category) => ({ category, text: `c${category}` }));
    state.extras.labelOffsets = { "callout-text-0": 0, "callout-text-1": 1, "callout-text-2": 2, title: 3 } as never;
    shiftIndexFields({ kind: "category-remove", index: 0 });
    expect(state.decorations.callouts.map((c) => c.text)).toEqual(["c1", "c2"]);
    expect({ ...(state.extras.labelOffsets as object) }).toEqual({
      "callout-text-0": 1,
      "callout-text-1": 2,
      title: 3,
    });
    delete state.decorations.callouts;
  });
  it("so does a band's", () => {
    state.kind = "stacked";
    state.decorations.bands = [
      { axis: "x", from: 0, to: 0, label: "a" },
      { axis: "y", from: 1, to: 2, label: "b" },
    ];
    state.extras.labelOffsets = { "band-label-0": 0, "band-label-1": 1 } as never;
    shiftIndexFields({ kind: "category-remove", index: 0 });
    expect({ ...(state.extras.labelOffsets as object) }).toEqual({ "band-label-0": 1 });
    delete state.decorations.bands;
  });
  it("small multiples number every panel's series 0, so a row that comes or goes moves no nudge", () => {
    state.extras.multiples = {};
    for (const kind of ["stacked", "line", "radar"] as const) {
      expect(nudged(kind, "label-0-1", "series-insert")).toEqual(["label-0-1"]);
      expect(nudged(kind, "label-0-1", "category-insert")).toEqual(["label-0-2"]);
    }
    // A heatmap draws none.
    expect(nudged("heatmap", "row-1", "series-insert")).toEqual(["row-2"]);
    delete state.extras.multiples;
  });
  it("heatmap, gantt and cascade names follow their axis", () => {
    expect(nudged("heatmap", "col-1", "category-insert")).toEqual(["col-2"]);
    expect(nudged("heatmap", "col-total-1", "category-insert")).toEqual(["col-total-2"]);
    expect(nudged("heatmap", "row-1", "series-insert")).toEqual(["row-2"]);
    expect(nudged("heatmap", "row-total-1", "series-insert")).toEqual(["row-total-2"]);
    expect(nudged("heatmap", "cell-label-1-2", "series-insert")).toEqual(["cell-label-2-2"]);
    expect(nudged("heatmap", "cell-label-1-2", "category-insert")).toEqual(["cell-label-1-3"]);
    expect(nudged("gantt", "bar-label-1", "category-insert")).toEqual(["bar-label-2"]);
    expect(nudged("cascade", "drop-label-1", "category-insert")).toEqual(["drop-label-2"]);
    expect(nudged("cascade", "drop-value-1", "category-insert")).toEqual(["drop-value-2"]);
    expect(nudged("cascade", "drop-value-1", "series-insert")).toEqual(["drop-value-1"]);
  });
  it("names counted by something that is neither a row nor a column stay where they are", () => {
    for (const key of ["group-label-1", "series-label-1", "combo-series-label-1"]) {
      for (const kind of ["treemap", "sunburst", "combo"] as const) {
        expect(nudged(kind, key, "category-insert")).toEqual([key]);
        expect(nudged(kind, key, "series-insert")).toEqual([key]);
      }
    }
  });

  // Every name a kind emits that ends in a number is either followed or deliberately left (counted by something else).
  const variants: [string, ChartConfig][] = [
    ...CHART_KINDS.map((k) => [k.kind, decorated(k.kind)] as [string, ChartConfig]),
    ["bump", { ...decorated("line"), decorations: { ...decorated("line").decorations, bump: true } }],
    ["pie-breakout", { ...decorated("pie"), pie: { breakout: [1, 2] } } as ChartConfig],
    ...CHART_KINDS.flatMap((k) =>
      Object.entries(DECORATED).map(
        ([what, decorations]) => [`${k.kind}, ${what}`, { ...decorated(k.kind), decorations }] as [string, ChartConfig],
      ),
    ),
    ...CHART_KINDS.map(
      (k) => [`${k.kind}, multiples`, { ...decorated(k.kind), multiples: {} }] as [string, ChartConfig],
    ),
  ];
  it.each(variants)("%s: every numbered text name is a shape the shift knows", (label, cfg) => {
    const names = [...textNodes(cfg).keys()].map((n) => n.replace(/^p\d+-/, ""));
    const unknown = names.filter((n) => /\d/.test(n) && !nudgeAxes(cfg.kind, n));
    expect(unknown, label).toEqual([]);
  });

  // A scatter's point label is the point's place in the list of points that HAVE both coordinates, not its column.
  describe("scatter point labels follow the point through the datasheet", () => {
    const cfg = (): ChartConfig =>
      ({
        ...sampleConfig("scatter"),
        data: {
          categories: ["A", "B", "C", "D"],
          series: [
            { name: "X", values: [1, null, 3, 4] },
            { name: "Y", values: [1, 2, 3, 4] },
          ],
        },
        decorations: { segmentLabels: true },
      }) as ChartConfig;
    const run = (key: string, edit: string, index: number) => {
      state.kind = "scatter";
      state.sheet = dataToSheet(cfg().data);
      state.extras.labelOffsets = { [key]: { dx: 1, dy: 1 } } as never;
      shiftIndexFields({ kind: edit, index });
      return Object.keys(state.extras.labelOffsets ?? {});
    };
    it("the points are A, C, D, so label-1 is C", () => {
      expect(textNodes(cfg()).get("label-1")).toBe("C");
    });
    it("a blank column in front adds no point, so nothing renumbers", () => {
      expect(run("label-1", "category-insert", 0)).toEqual(["label-1"]);
      expect(run("label-1", "category-insert", 2)).toEqual(["label-1"]);
    });
    it("removing a point in front renumbers the ones behind it, removing a blank column does not", () => {
      expect(run("label-1", "category-remove", 0)).toEqual(["label-0"]);
      expect(run("label-1", "category-remove", 1)).toEqual(["label-1"]);
      expect(run("label-1", "category-remove", 3)).toEqual(["label-1"]);
    });
    it("removing the point itself drops its nudge", () => {
      expect(run("label-1", "category-remove", 2)).toEqual([]);
    });
    it("a series edit moves no point", () => {
      expect(run("label-1", "series-insert", 0)).toEqual(["label-1"]);
    });
    it("a nudge on a point that is not there is dropped, not left to land on another", () => {
      expect(run("label-9", "category-remove", 0)).toEqual([]);
    });
  });
});
