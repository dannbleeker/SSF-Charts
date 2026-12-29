import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { overlaps, tightBox } from "../src/core/collide";
import type { LineNode, RectNode, SceneNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/**
 * A number that does not fit in its bar goes beside it. The side was chosen by the room alone, so the zero line struck its sign
 * ("-9" read as 9), the rule over a group of details ran through it, or a target's hatched gap was drawn over it.
 */
const chart = (
  width: number,
  height: number,
  values: (number | null)[],
  more: object = {},
  target?: (number | null)[],
) =>
  ({
    kind: "waterfall",
    horizontal: true,
    width,
    height,
    waterfall: { totalIndices: [0, values.length - 1] },
    data: {
      categories: values.map((_, i) => `C${i}`),
      series: [{ name: "S", values }, ...(target ? [{ name: "Target", values: target }] : [])],
    },
    ...more,
  }) as ChartConfig;

const UP = { horizontal: false };
const stack = (horizontal: boolean) =>
  chart(480, 300, [], {
    horizontal,
    waterfall: { totalIndices: [2] },
    data: {
      categories: ["Start", "Volume", "End"],
      series: [
        { name: "Units", values: [60, 30, null] },
        { name: "Price", values: [40, 25, null] },
        { name: "Target", values: [null, 80, null] },
      ],
    },
  });

const stacked = (a: (number | null)[], b: (number | null)[], target: (number | null)[], more: object) =>
  chart(480, 300, [], {
    waterfall: { totalIndices: [] },
    data: {
      categories: a.map((_, i) => `C${i}`),
      series: [
        { name: "Units", values: a },
        { name: "Price", values: b },
        { name: "Target", values: target },
      ],
    },
    ...more,
  });

/** What is wrong with the numbers of a chart: struck by a line that is drawn over them, or under a gap's hatch. */
function faults(cfg: ChartConfig): string[] {
  const nodes = buildChart(cfg).nodes;
  const bars = new Map(nodes.flatMap((n) => (n.kind === "rect" ? [[n.name ?? "", n] as const] : [])));
  const numbers = nodes.filter(
    (n): n is TextNode => n.kind === "text" && /^(?:target-gap-)?label-\d+(?:-s\d+)?$/.test(n.name ?? "") && !!n.text,
  );
  const out: string[] = [];
  for (const n of numbers) {
    const ink = tightBox(n);
    const bar = bars.get(n.name!.replace("label", "bar"));
    const inside = !!bar && overlaps(ink, bar);
    const strikes = (l: SceneNode) =>
      l.kind === "line" &&
      /^(baseline$|connector-|value-line-)/.test(l.name ?? "") &&
      (l.x1 === l.x2
        ? l.x1 > ink.x + 0.1 && l.x1 < ink.x + ink.w - 0.1 && l.y1 < ink.y + ink.h && l.y2 > ink.y
        : l.y1 > ink.y + 0.1 && l.y1 < ink.y + ink.h - 0.1 && l.x1 < ink.x + ink.w && l.x2 > ink.x);
    if (!inside) for (const l of nodes.filter(strikes)) out.push(`${n.text} struck by ${l.name}`);
    for (const o of numbers) if (o !== n && overlaps(ink, tightBox(o))) out.push(`${n.text} over ${o.text}`);
    for (const o of nodes)
      if (o.kind === "text" && /^legend-/.test(o.name ?? "") && overlaps(ink, tightBox(o)))
        out.push(`${n.text} over ${o.text}`);
    const at = nodes.indexOf(n);
    const hidden = (g: SceneNode): g is RectNode =>
      g.kind === "rect" && /^target-gap-\d/.test(g.name ?? "") && nodes.indexOf(g) > at && overlaps(ink, g);
    if (nodes.some(hidden)) out.push(`${n.text} under its gap`);
  }
  return out;
}

describe("a number beside its bar", () => {
  it.each<[string, ChartConfig]>([
    ["a gap at the left of the bar", chart(320, 300, [757000, 123000, null], {}, [null, 31611, null])],
    ["a row its gap fills", chart(220, 240, [12320000, 0, 5030000, null], {}, [null, 4873768, 6487078, null])],
    ["a gap over the whole bar", chart(220, 150, [13820000, -3260000, null], {}, [4458644, null, 524165])],
    [
      "the rule over a group of details",
      chart(480, 300, [10000000, -400000, -250000, -150000, null], {
        waterfall: { totalIndices: [0, 4], detailGroups: [{ of: 1, indices: [2, 3] }] },
      }),
    ],
    ["the zero line, on the left", chart(220, 360, [-26900, 35200, -1700, null])],
    ["the zero line, on the right", chart(320, 360, [816, -836, -9, null])],
    ["the zero line, on a flat chart", chart(320, 150, [-54, 39, 645, null])],
    ["a gap and the zero line, on a chart that stands", chart(480, 300, [-10, -50, null], UP, [null, -2, null])],
    ["a gap past zero, on a chart that stands", chart(480, 300, [30, -27, -30, null], UP, [null, 40, null, null])],
    ["the gap's own label and the zero line", chart(480, 300, [-45, 22, null], {}, [null, -4, null])],
    ["two numbers under one gap", stack(true)],
    ["two numbers under one gap, on a chart that stands", stack(false)],
    ["the zero line, on a chart that stands", chart(320, 300, [85, -93, 5, null], { horizontal: false })],
  ])("%s", (_, cfg) => {
    expect(faults(cfg)).toEqual([]);
  });

  it.each<[string, ChartConfig, string]>([
    [
      "two numbers its gap covers",
      stacked([133, 15, 50, 45, 5], [126, 43, 52, 35, 15], [null, 303, 257, 26, null], {
        ...UP,
        waterfall: { totalIndices: [4] },
      }),
      "Gap -473",
    ],
    [
      "a chart whose series are named over it",
      stacked([200, -20, -10, 0], [100, -20, -20, 0], [5, null, null, null], UP),
      "Gap -295",
    ],
    [
      "a mean line",
      {
        kind: "waterfall",
        width: 458,
        height: 159,
        horizontal: false,
        data: {
          categories: ["Cat 0", "Cat 1", "Cat 2", "Cat 3", "Cat 4", "Cat 5", "Cat 6", "Cat 7"],
          series: [
            { name: "S0", values: [11, 64, -35, 78, -3, 0, 41, -16] },
            { name: "Target", values: [-47, null, null, 105, 119, 130, 54, null] },
          ],
        },
        waterfall: { totalIndices: [], detailGroups: [{ of: 2, indices: [3] }] },
        decorations: { segmentLabels: true, seriesLabels: true, valueLines: [{ mode: "mean" }] },
        title: "Bridge to target",
      } as ChartConfig,
      "Gap -48",
    ],
    [
      "a broken axis",
      chart(
        480,
        300,
        [4, -3, 60, null],
        {
          ...UP,
          waterfall: { totalIndices: [3] },
          axisBreak: { from: 10, to: 40 },
          decorations: { valueLines: [{ mode: "mean" }] },
        },
        [null, 3, null, 162],
      ),
      "Gap +2",
    ],
  ])("the size of a gap is printed clear of everything, beside %s", (_, cfg, size) => {
    expect(faults(cfg)).toEqual([]);
    expect(buildChart(cfg).nodes.flatMap((n) => (n.kind === "text" ? [n.text] : []))).toContain(size);
  });

  it("no gap over or under numbers of its column loses its size", () => {
    let seed = 11;
    const rnd = () => (seed = (seed * 16807) % 2147483647) / 2147483647;
    const bad: string[] = [];
    for (let k = 0; k < 1500; k++) {
      const row = () => [1, 2, 3, 4].map(() => Math.round(rnd() * 200 - 60));
      const cfg = stacked(row(), row(), row(), { horizontal: k % 2 > 0 });
      const said = buildChart(cfg).nodes.filter(
        (n) => n.kind === "text" && /^target-gap-label/.test(n.name ?? "") && n.text,
      );
      // A sideways row whose bars reach from edge to edge has no place beside them.
      const full = (c: string) => {
        const bars = buildChart(cfg).nodes.flatMap((n) =>
          n.kind === "rect" && n.name?.startsWith(`bar-${c}-`) ? [n] : [],
        );
        return cfg.horizontal && Math.max(...bars.map((r) => r.x + r.w)) - Math.min(...bars.map((r) => r.x)) > 430;
      };
      const gaps = buildChart(cfg).nodes.filter(
        (n) => n.kind === "rect" && /^target-gap-\d/.test(n.name ?? "") && n.w < 400 && !full(n.name!.slice(11)),
      );
      if (said.length < gaps.length) bad.push(JSON.stringify(cfg.data.series.map((s) => s.values)) + cfg.horizontal);
      for (const f of faults(cfg)) bad.push(JSON.stringify(cfg.data.series.map((s) => s.values)) + cfg.horizontal + f);
    }
    expect(bad.slice(0, 5), String(bad.length)).toEqual([]);
  });

  it("prints the change beside a gap that lies over its bar", () => {
    const nodes = buildChart(chart(320, 300, [757000, 123000, null], {}, [null, 31611, null])).nodes;
    expect(nodes.some((n) => n.kind === "text" && n.name === "label-1" && n.text === "+123,000")).toBe(true);
  });

  it("no line at a value runs through the size of a gap: the difference arrow's levels, a mean", () => {
    let seed = 5;
    const rnd = () => (seed = (seed * 16807) % 2147483647) / 2147483647;
    const bad: string[] = [];
    let seen = 0;
    for (let k = 0; k < 600; k++) {
      const values = [100, 1, 1, 1].map((v) => (v > 1 ? v : Math.round(rnd() * 40 - 20)));
      const target = [...values, 0].map(() => 80 + Math.round(rnd() * 30));
      const decorations = { difference: { from: 0, to: 4 }, ...(k % 2 ? { valueLines: [{ mode: "mean" }] } : {}) };
      const nodes = buildChart(chart(480, 300, [...values, null], { ...UP, decorations }, target)).nodes;
      const levels = nodes.filter(
        (n): n is LineNode => n.kind === "line" && /^(diff-level|value-line)/.test(n.name ?? "") && n.y1 === n.y2,
      );
      for (const t of nodes) {
        if (t.kind !== "text" || !t.name?.startsWith("target-gap-label") || !t.text) continue;
        const b = tightBox(t);
        seen++;
        for (const l of levels)
          if (l.x1 < b.x + b.w && l.x2 > b.x && l.y1 > b.y + b.h * 0.3 && l.y1 < b.y + b.h * 0.7)
            bad.push(`${values} ${target}: ${t.text} ${l.name}`);
      }
    }
    expect(seen).toBeGreaterThan(1000);
    expect(bad.slice(0, 5), String(bad.length)).toEqual([]);
  });

  it("holds for charts of many values and sizes", () => {
    let seed = 7;
    const rnd = () => (seed = (seed * 16807) % 2147483647) / 2147483647;
    const bad: string[] = [];
    for (let k = 0; k < 1500; k++) {
      const scale = [1, 100, 10000][k % 3];
      const values = Array.from({ length: 2 + (k % 4) }, () => Math.round((rnd() * 200 - 80) * scale));
      const target = k % 2 ? undefined : [...values.map(() => Math.round(rnd() * 150 * scale)), null];
      const size = [220 + Math.round(rnd() * 480), 150 + Math.round(rnd() * 250)] as const;
      const cfg = chart(...size, [...values, null], { horizontal: k % 5 > 1 }, target);
      for (const f of faults(cfg)) bad.push(`${size} ${values} ${target}: ${f}`);
    }
    expect(bad.slice(0, 5), String(bad.length)).toEqual([]);
  });
});
