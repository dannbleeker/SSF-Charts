import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { tightBox } from "../src/core/collide";
import type { LineNode, RectNode, SceneNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import { typedNumber } from "../src/taskpane/cell-number";

const named = (nodes: SceneNode[], name: string) => nodes.find((n) => n.name === name)!;
const data = (categories: string[], series: [string, number[]][]) => ({
  categories,
  series: series.map(([name, values]) => ({ name, values })),
});
/** Whether a number's digits are clear of the bubble. */
const read = (nodes: SceneNode[], label: string) => {
  const t = tightBox(named(nodes, label) as TextNode);
  const b = named(nodes, "callout-box-0") as RectNode;
  return t.y + t.h * 0.2 >= b.y + b.h || t.y + t.h * 0.8 <= b.y || t.x >= b.x + b.w || t.x + t.w <= b.x;
};

describe("a number under a callout's bubble", () => {
  it("is lifted where only a callout's tail, trimmed later, stands over the bubble", () => {
    const nodes = buildChart({
      kind: "stacked",
      width: 240,
      height: 180,
      style: { fontSize: 14 },
      data: data(
        ["2022", "2023", "2024", "2025"],
        [
          ["Enterprise", [34, 40, 47, 56]],
          ["SMB", [22, 26, 31, 35]],
          ["Consumer", [18, 17, 19, 22]],
        ],
      ),
      decorations: { totals: true, cagr: { from: 0, to: 3 }, callouts: [{ text: "New contract signed", category: 1 }] },
    }).nodes;
    expect(read(nodes, "total-3")).toBe(true);
  });

  it("is lifted across a thin line rather than left unread", () => {
    const nodes = buildChart({
      kind: "line",
      width: 240,
      height: 240,
      style: { fontSize: 14 },
      data: data(
        ["20240", "EMEA1", "EMEA2", "EMEA3", "South4", "North5"],
        [
          ["Direct to consumer0", [-7, -5, -43, 24, 2, -1]],
          ["East1", [-41, 4, 41, -24, 14, 4]],
          ["East2", [-6, -21, 21, 30, -39, 44]],
        ],
      ),
      decorations: { callouts: [{ text: "New contract signed", category: 4 }] },
    }).nodes;
    expect(read(nodes, "label-1-3")).toBe(true);
  });
});

it("keeps series names off each other where a callout leaves no room to stack them", () => {
  const nodes = buildChart({
    kind: "line",
    width: 320,
    height: 200,
    data: data(
      ["Q1", "Q2", "Q3", "Q4"],
      [
        ["North America", [20, 40, 60, 100]],
        ["South America", [35, 50, 55, 99]],
      ],
    ),
    decorations: {
      callouts: [2, 3].map((category) => ({ text: "Record high after the new contract", category })),
    },
  }).nodes;
  const [first, second] = [0, 1].map((s) => tightBox(named(nodes, `series-label-${s}`) as TextNode));
  // The first series ends higher, so its name stays over the second's.
  expect(first.y + first.h).toBeLessThanOrEqual(second.y + 0.5);
});

it("draws a series' growth arrow level on a 100% chart", () => {
  const cfg: ChartConfig = {
    kind: "stacked100",
    width: 480,
    height: 300,
    data: {
      ...data(
        ["2024", "2025"],
        [
          ["Ours", [20, 40]],
          ["Rest", [30, 30]],
        ],
      ),
      hundredPercent: [null, 200],
    },
    decorations: { cagr: { from: 0, to: 1, series: 0 } },
  };
  const line = named(buildChart(cfg).nodes, "cagr-line") as LineNode;
  expect(line.y1).toBeCloseTo(line.y2, 6);
});

it("takes every minus sign a cell takes in the pane's own boxes", () => {
  for (const minus of ["-", "\u2212", "\u2012", "\u2013", "\ufe63", "\uff0d"])
    expect(typedNumber(`${minus}5`)).toBe(-5);
});
