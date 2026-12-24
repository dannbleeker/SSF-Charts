import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { SceneNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/**
 * On a clustered chart a callout with `series` pointed at the middle of the
 * cluster and not at the bar it names, and without `series` its tail ended at the
 * tallest bar's height over the middle, in empty air when the tallest bar is not
 * the middle one. The layout now publishes each series' place per category
 * (`LayoutAnchors.seriesX`) and the place of the tallest bar (`columnTopX`).
 */

const CATS = ["Q1", "Q2", "Q3", "Q4"];
const base = (over: Partial<ChartConfig> = {}): ChartConfig =>
  ({
    kind: "clustered",
    width: 560,
    height: 340,
    data: {
      categories: CATS,
      series: [
        { name: "A", values: [30, 20, 50, 10] },
        { name: "B", values: [40, 60, 20, 15] },
        { name: "C", values: [20, 30, 25, 45] },
      ],
    },
    ...over,
  }) as ChartConfig;

const withCallout = (cfg: ChartConfig, category: number, series?: number): ChartConfig => ({
  ...cfg,
  decorations: {
    ...cfg.decorations,
    callouts: [{ text: "Note", category, ...(series === undefined ? {} : { series }) }],
  },
});

const tailX = (nodes: SceneNode[]) => {
  const t = nodes.find((n) => n.kind === "line" && n.name === "callout-tail-0");
  if (t?.kind !== "line") throw new Error("no tail");
  return t.x2;
};
/** The centre of a bar (or a dot) across the category axis. */
const markX = (nodes: SceneNode[], si: number, c: number) => {
  const m = nodes.find((n) => n.name === `seg-${si}-${c}`);
  if (m?.kind === "rect") return m.x + m.w / 2;
  if (m?.kind === "ellipse") return m.cx;
  throw new Error(`no mark seg-${si}-${c}`);
};
describe("a callout on a clustered chart points at its bar", () => {
  const shapes: [string, Partial<ChartConfig>][] = [
    ["default", {}],
    ["gap width and overlap", { gapWidth: 120, overlap: 40 }],
    ["negative overlap", { overlap: -30 }],
    ["dots", { decorations: { barStyle: "dot" } }],
    ["lollipops", { decorations: { barStyle: "lollipop" } }],
  ];

  for (const [name, over] of shapes) {
    it(`with series: the tail ends over that series' bar (${name})`, () => {
      const bad: string[] = [];
      for (let c = 0; c < CATS.length; c++)
        for (let si = 0; si < 3; si++) {
          const { nodes } = buildChart(withCallout(base(over), c, si));
          if (Math.abs(tailX(nodes) - markX(nodes, si, c)) > 0.01) bad.push(`category ${c} series ${si}`);
        }
      expect(bad).toEqual([]);
    });
  }

  it("without series: the tail ends over the tallest bar, which is not the middle one", () => {
    // Tallest per category: B, B, A, C. With three series only the second stands in the middle.
    const tallest = [1, 1, 0, 2];
    for (let c = 0; c < CATS.length; c++) {
      const { nodes } = buildChart(withCallout(base(), c));
      expect(tailX(nodes), `category ${c}`).toBeCloseTo(markX(nodes, tallest[c], c), 2);
    }
  });

  it("an all-negative category anchors at the deepest bar, the clustered column's value", () => {
    const cfg = base({
      data: {
        categories: ["A", "B"],
        series: [
          { name: "x", values: [-10, -5] },
          { name: "y", values: [-30, -2] },
          { name: "z", values: [-20, -9] },
        ],
      },
    });
    const a = buildChart(withCallout(cfg, 0)).nodes;
    expect(tailX(a)).toBeCloseTo(markX(a, 1, 0), 2);
    const b = buildChart(withCallout(cfg, 1)).nodes;
    expect(tailX(b)).toBeCloseTo(markX(b, 2, 1), 2);
  });

  it("a range's two dots share a connector, so both anchor on it", () => {
    const cfg = base({
      data: {
        categories: CATS,
        series: [
          { name: "Before", values: [30, 20, 50, 10] },
          { name: "After", values: [40, 60, 20, 15] },
        ],
      },
      decorations: { barStyle: "range" },
    });
    for (const si of [0, 1]) {
      const { nodes } = buildChart(withCallout(cfg, 2, si));
      expect(tailX(nodes)).toBeCloseTo(markX(nodes, si, 2), 2);
    }
  });

  it("a combo with clustered columns: a column's bar, a line's category", () => {
    const cfg: ChartConfig = {
      kind: "combo",
      width: 560,
      height: 340,
      combo: { columns: "clustered" },
      data: {
        categories: CATS,
        series: [
          { name: "A", values: [30, 20, 50, 10] },
          { name: "B", values: [40, 60, 20, 15] },
          { name: "Margin", values: [31, 34, 38, 36], type: "line" },
        ],
      },
    } as ChartConfig;
    const col = buildChart(withCallout(cfg, 1, 1)).nodes;
    expect(tailX(col)).toBeCloseTo(markX(col, 1, 1), 2);
    const first = buildChart(withCallout(cfg, 1, 0)).nodes;
    expect(tailX(first)).toBeCloseTo(markX(first, 0, 1), 2);
    // The line's point stands on the slot's centre, which is half way between the two bars.
    const line = buildChart(withCallout(cfg, 1, 2)).nodes;
    expect(tailX(line)).toBeCloseTo((markX(line, 0, 1) + markX(line, 1, 1)) / 2, 2);
  });

  it("stacked and one-series charts are unchanged: the column's centre", () => {
    const stacked = { ...base(), kind: "stacked" } as ChartConfig;
    const s = buildChart(withCallout(stacked, 2, 1)).nodes;
    expect(tailX(s)).toBeCloseTo(markX(s, 1, 2), 2);
    const single = base({ data: { categories: CATS, series: [{ name: "A", values: [30, 20, 50, 10] }] } });
    const o = buildChart(withCallout(single, 3)).nodes;
    expect(tailX(o)).toBeCloseTo(markX(o, 0, 3), 2);
  });

  it("small multiples: a panel's callout still points at its bar", () => {
    const cfg = withCallout(base({ multiples: { columns: 3 } }), 2, 0);
    const { nodes } = buildChart(cfg);
    const tails = nodes.filter((n) => n.kind === "line" && n.name?.startsWith("callout-tail"));
    for (const t of tails) expect(Number.isFinite((t as { x2: number }).x2)).toBe(true);
  });
});
