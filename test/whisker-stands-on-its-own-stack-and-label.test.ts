import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { tightBox } from "../src/core/collide";
import type { LineNode, RectNode, SceneNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/**
 * Where an error whisker stands, and what is moved off it:
 * - a clustered-stacked chart whose stacks all go down stands the whisker on the stack with the lowest foot;
 * - a line's whisker belongs to ONE series, and another series' label it strikes steps beside it;
 * - a clustered-stacked chart's total over the stack that carries the whisker clears it, and so do the caps.
 */

const CATS = ["Q1", "Q2", "Q3", "Q4"];
const make = (over: Partial<ChartConfig>, series: ChartConfig["data"]["series"]): ChartConfig =>
  ({ kind: "stacked", width: 520, height: 320, data: { categories: CATS, series }, ...over }) as ChartConfig;
const lines = (nodes: SceneNode[]) =>
  nodes.filter((n): n is LineNode => n.kind === "line" && /^error(-cap-(hi|lo))?-\d+$/.test(n.name ?? ""));
const text = (nodes: SceneNode[], name: string) => {
  const t = nodes.find((n): n is TextNode => n.kind === "text" && n.name === name);
  if (!t) throw new Error(`no ${name}`);
  return t;
};
/** Does the painted text meet any stem or cap of whisker `c`? */
const struck = (nodes: SceneNode[], t: TextNode, c: number) => {
  const b = tightBox(t);
  return lines(nodes)
    .filter((l) => l.name?.endsWith(`-${c}`))
    .some(
      (l) =>
        b.x < Math.max(l.x1, l.x2) + 0.5 &&
        b.x + b.w > Math.min(l.x1, l.x2) - 0.5 &&
        b.y < Math.max(l.y1, l.y2) + 0.5 &&
        b.y + b.h > Math.min(l.y1, l.y2) - 0.5,
    );
};
const capY = (nodes: SceneNode[], c: number) => (nodes.find((n) => n.name === `error-cap-hi-${c}`) as LineNode).y1;

describe("an error whisker on a clustered-stacked chart that only goes down", () => {
  it("stands on the stack with the lowest foot, at its centre", () => {
    const s = buildChart(
      make({}, [
        { name: "A1", values: [-40, -50, -30, -45], stack: 0 },
        { name: "A2", values: [-20, -25, -15, -22], stack: 0 },
        { name: "B1", values: [-30, -35, -60, -20], stack: 1 },
        { name: "B2", values: [-10, -12, -25, -8], stack: 1 },
        { name: "Error", values: [5, 6, 4, 7] },
      ]),
    );
    const stem = s.nodes.find((n) => n.name === "error-2") as LineNode;
    const foot = s.nodes.find((n) => n.name === "seg-3-2") as RectNode; // stack B is the deeper one in Q3
    expect(stem.x1).toBeCloseTo(foot.x + foot.w / 2, 1);
  });
});

describe("a line's whisker and the other series' labels", () => {
  const cfg = make({ kind: "line", decorations: { segmentLabels: true } }, [
    { name: "Revenue", values: [100, 112, 125, 150] },
    { name: "Cost", values: [80, 85, 95, 100] },
    { name: "Error", values: [12, 14, 10, 16] },
  ]);
  it("lifts only the whisker's own label above the cap and steps the other beside the stem", () => {
    const s = buildChart(cfg);
    const own = text(s.nodes, "label-0-0");
    const other = text(s.nodes, "label-1-0");
    expect(tightBox(own).y + tightBox(own).h).toBeLessThanOrEqual(capY(s.nodes, 0));
    expect(struck(s.nodes, other, 0)).toBe(false);
    const a = tightBox(own);
    const b = tightBox(other);
    expect(a.x < b.x + b.w && a.x + a.w > b.x && a.y < b.y + b.h && a.y + a.h > b.y).toBe(false);
  });
});

describe("totals of a clustered-stacked chart and the whisker's caps", () => {
  const series = [
    { name: "S0", values: [140, 150, 130, 145], stack: 0 },
    { name: "S1", values: [120, 125, 115, 122], stack: 0 },
    { name: "S2", values: [130, 135, 160, 120], stack: 1 },
    { name: "Error", values: [15, 16, 14, 17] },
  ];
  for (const horizontal of [false, true]) {
    it(`the total over the whisker's stack clears it ${horizontal ? "sideways" : "upright"}`, () => {
      const s = buildChart(make({ horizontal, decorations: { totals: true } }, series));
      for (let c = 0; c < 4; c++) expect(struck(s.nodes, text(s.nodes, `total-${c}-s0`), c)).toBe(false);
    });
  }
  for (const horizontal of [false, true]) {
    it(`a clustered total is clear of the caps ${horizontal ? "sideways" : "upright"}`, () => {
      const s = buildChart(
        make({ kind: "clustered", horizontal, decorations: { totals: true } }, [
          { name: "A", values: [110, 90, 100, 120] },
          { name: "B", values: [216, 243, 150, 180] },
          { name: "C", values: [100, 120, 130, 140] },
          { name: "Error", values: [20, 25, 15, 20] },
        ]),
      );
      for (let c = 0; c < 4; c++) expect(struck(s.nodes, text(s.nodes, `total-${c}`), c)).toBe(false);
    });
  }
  // Found by search: the total stands on the category's middle, the whisker on the tallest bar beside it, so the cap
  // meets the number where the stem does not.
  const four = (horizontal: boolean, rows: number[][]) =>
    make({ kind: "clustered", horizontal, height: 340, decorations: { totals: true, segmentLabels: true } }, [
      ...rows.slice(0, -1).map((values, i) => ({ name: "S" + i, values })),
      { name: "Error", values: rows[rows.length - 1] },
    ]);
  const capOnly = [
    [
      false,
      [
        [77, 108, 49, 157],
        [165, 85, 68, 190],
        [164, 186, 140, 129],
        [33, 148, 110, 140],
        [30, 10, 20, 33],
      ],
      1,
    ],
    [
      true,
      [
        [146, 146, 30, 102],
        [21, 147, 124, 29],
        [66, 119, 153, 72],
        [167, 29, 132, 110],
        [38, 6, 33, 33],
      ],
      1,
    ],
  ] as const;
  for (const [horizontal, rows, c] of capOnly) {
    it(`the cap alone, ${horizontal ? "sideways" : "upright"}, does not cut the total`, () => {
      const s = buildChart(
        four(
          horizontal,
          rows.map((r) => [...r]),
        ),
      );
      expect(struck(s.nodes, text(s.nodes, `total-${c}`), c)).toBe(false);
    });
  }
});
