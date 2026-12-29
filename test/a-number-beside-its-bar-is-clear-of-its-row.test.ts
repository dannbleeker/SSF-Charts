import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { overlaps, tightBox } from "../src/core/collide";
import type { RectNode, SceneNode, TextNode } from "../src/core/scene";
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
      /^(baseline$|connector-)/.test(l.name ?? "") &&
      (l.x1 === l.x2
        ? l.x1 > ink.x + 0.1 && l.x1 < ink.x + ink.w - 0.1 && l.y1 < ink.y + ink.h && l.y2 > ink.y
        : l.y1 > ink.y + 0.1 && l.y1 < ink.y + ink.h - 0.1 && l.x1 < ink.x + ink.w && l.x2 > ink.x);
    if (!inside) for (const l of nodes.filter(strikes)) out.push(`${n.text} struck by ${l.name}`);
    for (const o of numbers) if (o !== n && overlaps(ink, tightBox(o))) out.push(`${n.text} over ${o.text}`);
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

  it("prints the change beside a gap that lies over its bar", () => {
    const nodes = buildChart(chart(320, 300, [757000, 123000, null], {}, [null, 31611, null])).nodes;
    expect(nodes.some((n) => n.kind === "text" && n.name === "label-1" && n.text === "+123,000")).toBe(true);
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
