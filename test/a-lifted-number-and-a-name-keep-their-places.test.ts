import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { overlaps, tightBox } from "../src/core/collide";
import { sampleConfig } from "../src/core/samples";
import type { RectNode, SceneNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

const texts = (nodes: SceneNode[]) => nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text);
const named = (nodes: SceneNode[], name: string) => texts(nodes).find((t) => t.name === name);
const rect = (nodes: SceneNode[], name: string) =>
  nodes.find((n): n is RectNode => n.kind === "rect" && n.name === name)!;
const centreIn = (t: TextNode, r: RectNode) => {
  const b = tightBox(t);
  const x = b.x + b.w / 2;
  const y = b.y + b.h / 2;
  return x > r.x && x < r.x + r.w && y > r.y && y < r.y + r.h;
};
const data = (categories: string[], series: [string, number[], "line"?][]) => ({
  categories,
  series: series.map(([name, values, type]) => ({ name, values, ...(type ? { type } : {}) })),
});

describe("a number under a callout's bubble", () => {
  it("stays in its segment", () => {
    const nodes = buildChart({
      kind: "stacked",
      width: 360,
      height: 300,
      style: { fontSize: 12 },
      data: data(
        ["North", "South", "East"],
        [
          ["Retail", [79, 85, 38]],
          ["Online", [28, 87, 76]],
          ["Wholesale", [61, 58, 99]],
        ],
      ),
      decorations: {
        segmentLabels: true,
        callouts: [
          { text: "New contract signed", category: 0 },
          { text: "Launch", category: 2 },
        ],
      },
    }).nodes;
    for (let s = 0; s < 3; s++)
      for (let c = 0; c < 3; c++)
        expect(centreIn(named(nodes, `label-${s}-${c}`)!, rect(nodes, `seg-${s}-${c}`))).toBe(true);
  });

  it("is not left hanging where a bubble was before it stepped off a growth arrow", () => {
    const plain = sampleConfig("combo");
    const cfg: ChartConfig = {
      ...plain,
      width: 360,
      height: 240,
      style: { fontSize: 12 },
      decorations: {
        ...plain.decorations,
        totals: true,
        cagr: { from: 0, to: 3 },
        callouts: [{ text: "New contract signed in Q3", category: 0 }],
      },
    };
    const nodes = buildChart(cfg).nodes;
    const total = tightBox(named(nodes, "total-2")!);
    const bubble = rect(nodes, "callout-box-0");
    const top = Math.min(...nodes.flatMap((n) => (n.kind === "rect" && /^seg-\d+-0$/.test(n.name ?? "") ? [n.y] : [])));
    const onColumn = top - (total.y + total.h) < 6;
    const onBubble = bubble.y - (total.y + total.h) >= -1 && bubble.y - (total.y + total.h) < 8;
    expect(onColumn || onBubble).toBe(true);
  });
});

it("keeps a combo's number where only a value line's label has yet to find its place", () => {
  const nodes = buildChart({
    kind: "combo",
    width: 480,
    height: 300,
    data: data(
      ["2021", "2022", "2023", "2024", "2025", "2026"],
      [
        ["Sales", [50, 59, 83, 30, 55, 77]],
        ["Target ", [65, 30, 22, 55, 84, 71], "line"],
        ["Forecast", [68, 67, 30, 47, 47, 67], "line"],
      ],
    ),
    decorations: { segmentLabels: true, totals: true, seriesLabels: true, valueLines: [{ mode: "mean" }] },
  }).nodes;
  expect(named(nodes, "combo-label-0-0")?.text).toBe("65");
});

it("keeps a sideways line's number on its point's side of the zero line", () => {
  const nodes = buildChart({
    kind: "line",
    width: 480,
    height: 300,
    horizontal: true,
    style: { fontSize: 10 },
    data: data(["a", "b", "c", "d", "e"], [["S", [-2, 2.6, 3, 0.2, 4.4]]]),
    decorations: { segmentLabels: true },
  }).nodes;
  const zero = nodes.find((n) => n.name === "baseline");
  const box = tightBox(named(nodes, "label-0-3")!);
  expect(box.x).toBeGreaterThan(zero?.kind === "line" ? zero.x1 : Infinity);
});

it("keeps line names in the order of their lines where numbers crowd the gutter", () => {
  const nodes = buildChart({
    kind: "line",
    width: 240,
    height: 180,
    style: { fontSize: 14 },
    data: data(
      ["2020", "2021", "2022", "2023", "2024", "2025", "2026", "2027"],
      [
        ["Europe", [44, 83, 51, 40, 84, 45, 74, 23]],
        ["Asia", [89, 57, 34, 37, 69, 90, 66, 41]],
        ["Nordics", [49, 71, 32, 64, 38, 68, 72, 47]],
        ["North", [87, 87, 86, 67, 67, 78, 33, 65]],
      ],
    ),
    decorations: { seriesLabels: true },
  }).nodes;
  const names = texts(nodes)
    .filter((t) => /^series-label-/.test(t.name ?? ""))
    .sort((a, b) => a.y - b.y);
  expect(names.map((t) => t.text)).toEqual(["North", "Nordics", "Asia", "Europe"]);
  const boxes = names.map(tightBox);
  expect(boxes.filter((a, i) => boxes.slice(i + 1).some((b) => overlaps(a, b)))).toEqual([]);
});

it("keeps a two-line name above the one under it when it has nowhere higher to go", () => {
  const nodes = buildChart({
    kind: "line",
    width: 360,
    height: 240,
    title: "Gross margin",
    style: { fontSize: 18 },
    data: data(
      ["Benelux", "North"],
      [
        ["West", [29629608, 86419690]],
        ["Research and development", [109876463, 62962917]],
        ["Retail", [109876463, 62962917]],
      ],
    ),
    decorations: { valueAxis: true },
  }).nodes;
  const boxes = texts(nodes)
    .filter((t) => /^series-label-/.test(t.name ?? ""))
    .map(tightBox);
  expect(boxes.filter((a, i) => boxes.slice(i + 1).some((b) => overlaps(a, b)))).toEqual([]);
});

it("drops a combo's number that a value line's number cannot get away from", () => {
  const nodes = buildChart({
    kind: "combo",
    width: 240,
    height: 180,
    style: { fontSize: 18 },
    data: data(
      ["2024", "2025", "2026", "2027", "2028"],
      [
        ["Nordics", [80, 75, 47, 70, 68]],
        ["West", [44, 47, 22, 61, 70], "line"],
      ],
    ),
    decorations: { totals: true, valueLines: [{ mode: "value", value: 45 }] },
    scale: { max: 500 },
  }).nodes;
  const value = tightBox(named(nodes, "value-line-label-0")!);
  const numbers = texts(nodes).filter((t) => /^combo-label-/.test(t.name ?? ""));
  expect(numbers.filter((t) => overlaps(tightBox(t), value))).toEqual([]);
});

it("lifts a number off a bubble within its own bar", () => {
  const nodes = buildChart({
    kind: "waterfall",
    width: 240,
    height: 180,
    style: { fontSize: 14 },
    data: data(["North", "South", "East", "West", "Retail"], [["Alpha", [75, 54, 75, 85, 0]]]),
    decorations: {
      callouts: [
        { text: "Price change", category: 0 },
        { text: "Launch", category: 3, series: 0 },
        { text: "New contract signed", category: 0, series: 0 },
      ],
      difference: { from: 0, to: 4 },
    },
  }).nodes;
  const value = tightBox(named(nodes, "label-3")!);
  const ink = { ...value, y: value.y + value.h * 0.2, h: value.h * 0.6 };
  expect(nodes.filter((n) => /^callout-box-/.test(n.name ?? "") && n.kind === "rect" && overlaps(ink, n))).toEqual([]);
});

it("does not lift a total onto the growth arrow", () => {
  const nodes = buildChart({
    kind: "stacked",
    width: 280,
    height: 180,
    title: "Revenue by segment",
    style: { fontSize: 14 },
    data: data(
      ["2022", "2023", "2024", "2025"],
      [
        ["Enterprise", [34, 40, 47, 56]],
        ["SMB", [22, 26, 31, 35]],
        ["Consumer", [18, 17, 19, 22]],
      ],
    ),
    decorations: {
      totals: true,
      cagr: { from: 0, to: 3 },
      callouts: [
        { text: "New contract signed", category: 3 },
        { text: "Launch", category: 3 },
      ],
    },
  }).nodes;
  const box = tightBox(named(nodes, "total-3")!);
  // The digits, not the box's air over and under them.
  const total = { ...box, y: box.y + box.h * 0.2, h: box.h * 0.6 };
  const head = nodes.find((n) => n.name === "cagr-head");
  expect(head?.kind === "arrowhead" && overlaps(total, { x: head.x - 5, y: head.y - 5, w: 10, h: 10 })).toBe(false);
});

it("does not stack a series name onto the title", () => {
  const nodes = buildChart({
    kind: "line",
    width: 240,
    height: 200,
    title: "Revenue and margin",
    style: { fontSize: 18 },
    data: data(
      ["Cat0", "Cat1", "Cat2", "Cat3", "Cat4", "Cat5"],
      [
        ["Online0", [43, null, 89, 79, 80, 27] as number[]],
        ["A1", [76, 36, 75, 81, 66, 95]],
        ["Retail2", [null, 81, 5, 79, 75, 23] as number[]],
        ["South3", [81, 80, 74, 65, 67, 78]],
      ],
    ),
    decorations: { valueAxis: true },
  }).nodes;
  const title = tightBox(named(nodes, "title")!);
  const names = texts(nodes).filter((t) => /^series-label-/.test(t.name ?? ""));
  expect(names.filter((t) => overlaps(tightBox(t), title))).toEqual([]);
});
