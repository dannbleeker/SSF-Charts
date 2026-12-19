// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { CHART_KINDS, sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";
import { nudgeAxes, shiftIndexFields } from "../src/taskpane/index-shift";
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
const withCategoryFirst = (cfg: ChartConfig): ChartConfig => {
  const out = clone(cfg);
  out.data.categories.unshift("Zed");
  for (const s of out.data.series) s.values.unshift(0);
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
    if (!nudgeAxes(before.kind, name)) continue;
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
  it("a sunburst's and a scatter's label number is its datasheet row", () => {
    expect(nudged("sunburst", "label-3", "category-insert")).toEqual(["label-4"]);
    expect(nudged("scatter", "label-3", "category-insert")).toEqual(["label-4"]);
  });
});
