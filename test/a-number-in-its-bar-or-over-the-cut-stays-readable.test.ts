import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { tightBox } from "../src/core/collide";
import type { RectNode, SceneNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

const build = (cfg: unknown) => buildChart(cfg as ChartConfig).nodes;
const texts = (nodes: SceneNode[]) => nodes.filter((n): n is TextNode => n.kind === "text");
const rects = (nodes: SceneNode[]) => nodes.filter((n): n is RectNode => n.kind === "rect");

/** Every white number in a bar is inked for that bar, so its middle has to stand on it. */
function whiteOffItsBar(nodes: SceneNode[]): string[] {
  const bars = new Map(rects(nodes).map((r) => [r.name, r]));
  return texts(nodes)
    .filter((t) => /^label-/.test(t.name ?? "") && t.color === "#ffffff")
    .filter((t) => {
      const bar = bars.get(`seg-${t.name!.slice(6)}`) ?? bars.get(`bar-${t.name!.slice(6)}`);
      const box = tightBox(t);
      const mid = box.y + box.h / 2;
      return !bar || mid < bar.y || mid > bar.y + bar.h;
    })
    .map((t) => `${t.name} ${t.text}`);
}

const values = (name: string, v: (number | null)[]) => ({ name, values: v });
const bars = {
  clustered: {
    kind: "clustered",
    width: 444,
    height: 238,
    style: { fontSize: 18 },
    data: {
      categories: ["Q1", "Q2", "Q3", "Q4"],
      series: [values("Sales", [22, 81, 86, 430]), values("Error", [29, 29, 28, 54])],
    },
    decorations: { seriesLabels: true, difference: { from: 0, to: 3 } },
  },
  stacked: {
    kind: "stacked",
    width: 288,
    height: 377,
    style: { fontSize: 10 },
    data: {
      categories: ["Q0", "Q1", "Category 2", "Q3", "Category 4", "Q5"],
      series: [
        values("South0", [49, -35, 23, 71, 206, 71]),
        values("South1", [64, 204, -47, -51, 36, -39]),
        values("Target", [576, 266, 790, 68, 264, 626]),
        values("Error", [45, 52, 43, 26, 33, 7]),
      ],
    },
    decorations: {
      valueAxis: false,
      segmentLabels: true,
      totals: false,
      seriesLabels: true,
      difference: { from: 0, to: 5, series: 0 },
    },
  },
  waterfall: {
    kind: "waterfall",
    width: 599,
    height: 292,
    title: "Title",
    style: { fontSize: 8 },
    data: {
      categories: ["Category 0", "Category 1", "Category 2", "Q3", "Category 4"],
      series: [values("A", [36000, 74000, 844000, 50000, null]), values("B", [42000, null, 46000, 53000, null])],
    },
    decorations: {
      valueAxis: false,
      segmentLabels: true,
      totals: true,
      seriesLabels: false,
      difference: { from: 0, to: 4 },
    },
    axisBreak: { from: 145000, to: 358000 },
    waterfall: { totalIndices: [3, 4] },
  },
};

describe("a number that stands in its bar stays in it", () => {
  for (const [name, cfg] of Object.entries(bars))
    it(`${name}: no white number is moved off its bar by a level line`, () => {
      expect(whiteOffItsBar(build(cfg))).toEqual([]);
    });
});

describe("a line's number over a broken axis", () => {
  it("is inked for the band it stands on, not for the column under it", () => {
    const nodes = build({
      kind: "combo",
      width: 480,
      height: 320,
      data: {
        categories: ["2023", "2024", "2025"],
        series: [
          { name: "Sales", color: "#1f3864", values: [520, 610, 940] },
          { name: "Cost", type: "line", values: [120, 130, 140] },
        ],
      },
      decorations: { valueAxis: true },
      axisBreak: { from: 100, to: 400 },
    });
    const band = rects(nodes).find((r) => r.name === "axis-break")!;
    const onBand = texts(nodes).filter((t) => {
      const box = tightBox(t);
      const mid = box.y + box.h / 2;
      return t.name?.startsWith("combo-label-") && mid > band.y && mid < band.y + band.h;
    });
    expect(onBand.length).toBeGreaterThan(0);
    expect(onBand.map((t) => t.color)).not.toContain("#ffffff");
  });
});

describe("a name under a bubble", () => {
  it("steps past a number to the room under it", () => {
    const series = (name: string, v: number[]) => values(name, v);
    const nodes = build({
      kind: "line",
      width: 320,
      height: 360,
      style: { fontSize: 18 },
      data: {
        categories: ["Q0", "Q1", "Q2", "Q3", "Q4", "Q5", "Q6", "Q7"],
        series: [
          series("Wholesale", [36, 59, 94, 127, 69, 110, 135, 36]),
          series("Online", [85, 7, 114, 110, 100, 140, 24, 142]),
          series("North 2", [22, 30, 69, 77, 103, 127, 18, 26]),
          series("North", [58, 24, 64, 81, 87, 137, 121, 141]),
          series("North", [121, 87, 98, 13, 50, 102, 140, 79]),
        ],
      },
      decorations: {
        callouts: [
          { text: "Record high after the new contract", category: 7, series: 1 },
          { text: "Launch", category: 7, series: 2 },
        ],
      },
    });
    const bubbles = rects(nodes).filter((r) => r.name?.startsWith("callout-box-"));
    const under = texts(nodes)
      .filter((t) => /^series-label-/.test(t.name ?? ""))
      .filter((t) => {
        const b = tightBox(t);
        const top = b.y + b.h * 0.2;
        const foot = b.y + b.h * 0.8;
        return bubbles.some((o) => o.x < b.x + b.w && b.x < o.x + o.w && o.y < foot && top < o.y + o.h);
      });
    expect(under.map((t) => t.text)).toEqual([]);
  });
});

describe("a chip for a mark that carries no notation", () => {
  const data = {
    categories: ["a", "b", "c"],
    series: [
      { name: "Plan", values: [5, 7, 6], pattern: "diagonal", scenario: "PL" },
      { name: "Actual", values: [6, 8, 9], pattern: "crosshatch" },
    ],
  };
  const chips = (cfg: object) =>
    rects(build({ data, width: 480, height: 320, ...cfg })).filter((r) => /chip/.test(r.name ?? ""));

  for (const cfg of [
    { kind: "line", horizontal: true },
    { kind: "area", horizontal: true },
    { kind: "mekko", horizontal: true },
    { kind: "combo", horizontal: true, combo: { columns: "area" } },
  ])
    it(`${JSON.stringify(cfg)}: every chip is solid, as the marks are`, () => {
      expect(chips(cfg)).toHaveLength(2);
      for (const c of chips(cfg)) {
        expect(c.pattern).toBeUndefined();
        expect(c.fill).not.toBe("none");
      }
    });

  it("keeps the notation on the columns that are painted with it", () => {
    expect(chips({ kind: "clustered", horizontal: true }).map((c) => c.pattern)).toEqual(["diagonal", "crosshatch"]);
  });
});
