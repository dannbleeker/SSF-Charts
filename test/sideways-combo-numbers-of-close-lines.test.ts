import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import { sharedInk } from "./helpers/label-ink";

/**
 * Sideways, the numbers of three or more lines stand beside their marks, and where the values of one category
 * are close they were printed through each other in a small frame ("212" and "270" at C3): the rule that drops
 * the one of a pair on each other skipped sideways labels. Of two on each other one goes, and the other stays.
 */
const repro = {
  kind: "combo",
  horizontal: true,
  secondaryAxis: true,
  width: 240,
  height: 260,
  data: {
    categories: ["C1", "C2", "C3"],
    series: [
      { name: "Col", values: [234, 260, 238] },
      { name: "L0", type: "line", values: [175, 279, 212] },
      { name: "L1", type: "line", values: [258, 194, 151] },
      { name: "L2", type: "line", values: [160, 186, 270] },
    ],
  },
  decorations: { labels: true, totals: true },
} as ChartConfig;

const pointLabels = (cfg: ChartConfig) =>
  buildChart(cfg).nodes.filter((n): n is TextNode => n.kind === "text" && /^combo-label-/.test(n.name ?? ""));

const crossed = (labels: TextNode[]) => {
  const out: string[] = [];
  for (let i = 0; i < labels.length; i++)
    for (let j = i + 1; j < labels.length; j++)
      if (sharedInk(labels[i], labels[j]) > 1)
        out.push(`${labels[i].name} ${labels[i].text} / ${labels[j].name} ${labels[j].text}`);
  return out;
};

describe("sideways combo numbers of close lines", () => {
  it("no two numbers are printed through each other, and the earlier line's stays", () => {
    const labels = pointLabels(repro);
    expect(crossed(labels)).toEqual([]);
    expect(labels.some((l) => l.name === "combo-label-0-2" && l.text === "212")).toBe(true);
  });

  it("holds over small frames and close values", () => {
    const bad: string[] = [];
    for (const [w, h] of [
      [240, 260],
      [200, 200],
      [300, 240],
    ])
      for (let k = 0; k < 12; k++) {
        const v = (s: number, c: number) => 150 + ((s * 37 + c * 53 + k * 29) % 120);
        const cfg = {
          ...repro,
          width: w,
          height: h,
          data: {
            categories: ["C1", "C2", "C3"],
            series: [
              { name: "Col", values: [234, 260, 238] },
              ...[0, 1, 2, 3].map((s) => ({ name: `L${s}`, type: "line", values: [0, 1, 2].map((c) => v(s, c)) })),
            ],
          },
        } as ChartConfig;
        for (const c of crossed(pointLabels(cfg))) bad.push(`${w}x${h} #${k}: ${c}`);
      }
    expect(bad).toEqual([]);
  });
});
