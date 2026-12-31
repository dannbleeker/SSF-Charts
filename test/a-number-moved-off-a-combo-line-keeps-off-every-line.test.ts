import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { tightBox } from "../src/core/collide";
import type { ChartConfig } from "../src/core/types";
import type { LineNode, SceneNode, TextNode } from "../src/core/scene";

// A column's number is moved out from under a combo's line once every line is drawn, so it lands on no value line, level
// line or zero line, and a line's own number does not stand against it.

const numbers = (nodes: SceneNode[]) =>
  nodes.filter((n): n is TextNode => n.kind === "text" && /^(label|total)-/.test(n.name ?? ""));

/** Whether a line of one of these names runs through the digits of `t`. */
const struck = (nodes: SceneNode[], t: TextNode, names: RegExp) => {
  const box = tightBox(t);
  const [x, y, h] = [box.x, box.y + box.h * 0.25, box.h * 0.5];
  return nodes
    .filter((n): n is LineNode => n.kind === "line" && names.test(n.name ?? ""))
    .some((l) => {
      const from = Math.max(Math.min(l.x1, l.x2), x);
      const to = Math.min(Math.max(l.x1, l.x2), x + box.w);
      if (l.x1 === l.x2)
        return l.x1 > x && l.x1 < x + box.w && Math.min(l.y1, l.y2) < y + h && Math.max(l.y1, l.y2) > y;
      if (from >= to) return false;
      const at = (q: number) => l.y1 + ((l.y2 - l.y1) * (q - l.x1)) / (l.x2 - l.x1);
      return Math.min(at(from), at(to)) < y + h && Math.max(at(from), at(to)) > y;
    });
};

const struckNumbers = (cfg: unknown, names: RegExp) => {
  const { nodes } = buildChart(cfg as ChartConfig);
  return numbers(nodes)
    .filter((t) => struck(nodes, t, names))
    .map((t) => `${t.name} ${t.text}`);
};

const combo = (width: number, height: number, columns: string, series: unknown[], more: object = {}) => ({
  kind: "combo",
  width,
  height,
  combo: { columns },
  data: { categories: "abcdefg".slice(0, (series[0] as { values: number[] }).values.length).split(""), series },
  decorations: { segmentLabels: true },
  ...more,
});

describe("a column's number under a combo's line", () => {
  it("moves to a place a value line does not run through either", () => {
    const cfg = combo(
      640,
      360,
      "stacked",
      [
        { name: "Other", values: [67, 42, 65, 75] },
        { name: "Online", values: [69, 74, 37, 77] },
        { name: "Margin %", type: "line", values: [32, 17, 24, 20] },
      ],
      { style: { fontSize: 18 }, decorations: { segmentLabels: true, valueLines: [{ mode: "value", value: 28 }] } },
    );
    expect(struckNumbers(cfg, /^(value-line-\d|combo-line)/)).toEqual([]);
  });

  it("is found a place up or down its bar where a value line crosses it and its neighbours stand close", () => {
    const cfg = {
      kind: "clustered",
      width: 480,
      height: 300,
      decorations: { segmentLabels: true, valueLines: [{ mode: "value", value: 64 }] },
      data: {
        categories: ["a", "b", "c", "d", "e"],
        series: [
          { name: "North", values: [175, 185, 180, 170, 130] },
          { name: "South", values: [179, 190, 188, 187, 129] },
          { name: "West", values: [160, 170, 165, 175, 120] },
        ],
      },
    };
    expect(struckNumbers(cfg, /^value-line-\d/)).toEqual([]);
  });

  const east = (values: number[]) => ({ name: "East", values });
  it.each([
    [
      "-57",
      combo(
        480,
        270,
        "waterfall",
        [
          east([74, 49, 66, 20, 36, 36, 69]),
          { name: "Core", values: [-30, -57, 79, 24, 8, 5, 62] },
          { name: "Margin", type: "line", values: [88, 17, 60, 36, 63, 42, 67] },
        ],
        { style: { fontSize: 8 }, scale: { max: 500 } },
      ),
    ],
    [
      "+670",
      combo(480, 180, "waterfall", [
        east([-230, 670, 440, 470]),
        { name: "l", type: "line", values: [470, 120, 890, 250] },
      ]),
    ],
    [
      "+190",
      combo(
        320,
        405,
        "waterfall",
        [
          east([50, 190, 230, -260, 840]),
          { name: "l", type: "line", values: [400, 520, 620, 660, 630] },
          { name: "Plan", type: "marker", values: [720, 680, 650, -600, 700] },
        ],
        { horizontal: true },
      ),
    ],
  ])("is not put on the zero line: %s", (_, cfg) => {
    expect(struckNumbers(cfg, /^baseline$/)).toEqual([]);
  });

  it("keeps a space from the line's own number beside it", () => {
    const { nodes } = buildChart(
      combo(
        620,
        420,
        "waterfall",
        [
          { name: "Delta", values: [40, 12, -8, 20, 6] },
          { name: "Extra", values: [10, 14, 6, 9, 12] },
          { name: "Plan", type: "line", values: [30, 72, 50, 95, 70] },
        ],
        { decorations: { segmentLabels: true, valueLines: [{ mode: "mean" }] } },
      ) as unknown as ChartConfig,
    );
    const at = (name: string) => tightBox(nodes.find((n) => n.name === name) as TextNode);
    const [segment, line] = [at("label-3-s1"), at("combo-label-0-3")];
    expect(line.x - (segment.x + segment.w)).toBeGreaterThan(8);
  });

  it("is placed quickly on a chart of many long lines", () => {
    const categories = ["a", "b", "c", "d"];
    const series: unknown[] = [{ name: "a", values: categories.map(() => 1000) }];
    for (let k = 0; k < 250; k++)
      series.push({
        name: `L${k}`,
        type: "line",
        values: categories.map((_, c) => (((c % 2 ? 250 - k : k) + 0.5) * 4000) / 250),
      });
    const cfg = {
      kind: "combo",
      width: 7199,
      height: 7199,
      combo: { columns: "waterfall" },
      style: { fontSize: 60 },
      data: { categories, series },
    };
    const from = Date.now();
    buildChart(cfg as unknown as ChartConfig);
    expect(Date.now() - from).toBeLessThan(8000);
  }, 60000);
});

describe("a line's number the growth arrow runs through", () => {
  it("steps to the side of its point", () => {
    const { nodes } = buildChart({
      kind: "combo",
      width: 900,
      height: 480,
      pareto: true,
      combo: { columns: "waterfall" },
      style: { fontSize: 14 },
      decorations: { totals: true, cagr: { from: 0, to: 1 } },
      data: {
        categories: ["EMEA", "North"],
        series: [
          { name: "Online", values: [80, 54] },
          { name: "EMEA", values: [76, 65] },
          { name: "Margin %", values: [41, 38], type: "line" },
        ],
      },
    } as unknown as ChartConfig);
    const number = nodes.find((n) => n.name === "combo-label-0-1") as TextNode;
    expect(number.text).toBe("100%");
    expect(struck(nodes, number, /^cagr-line$/)).toBe(false);
  });
});
