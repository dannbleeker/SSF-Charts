import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { textWidth } from "../src/core/scene";
import type { RectNode, SceneNode, TextNode } from "../src/core/scene";

const bridge = (series: { name: string; values: (number | null)[] }[], totals: number[]) =>
  buildChart({
    kind: "waterfall",
    width: 480,
    height: 300,
    data: { categories: series[0].values.map((_, i) => `Driver ${i}`), series },
    waterfall: { totalIndices: totals },
    decorations: { segmentLabels: true, categoryAxis: true },
    style: { fontSize: 12 },
  }).nodes;
const label = (nodes: SceneNode[], name: string) =>
  nodes.find((n): n is TextNode => n.kind === "text" && n.name === name)!;
const bar = (nodes: SceneNode[], name: string) =>
  nodes.find((n): n is RectNode => n.kind === "rect" && n.name === name)!;
const steps = [12000, 1500, -900, 1500, -900, 1500, -900, 1500, -900, 0];

/** White on a white slide: "+1,500" in a bar narrower than it read "1,50". */
it("a number wider than its bar stands over the bar, in the text's colour", () => {
  const nodes = bridge([{ name: "v", values: steps }], [0, 9]);
  for (const i of [0, 1, 3, 9]) {
    const [text, rect] = [label(nodes, `label-${i}`), bar(nodes, `bar-${i}`)];
    expect(textWidth(text.text, text.fontSize, text.bold), "the chart is one that has the problem").toBeGreaterThan(
      rect.w,
    );
    expect(text.y + text.h, text.text).toBeLessThanOrEqual(rect.y + 1);
    expect(text.color.toLowerCase()).not.toBe("#ffffff");
  }
});

it("a stacked bar's segment, which has no place over it, prints its number small enough for the bar", () => {
  const tall = [12000, 7500, -5900, 7500, -5900, 7500, -5900, 7500, -5900, 0];
  const nodes = bridge(
    [
      { name: "a", values: tall },
      { name: "b", values: tall.map((v) => v + 100) },
    ],
    [0, 9],
  );
  const inside = nodes.filter((n): n is TextNode => n.kind === "text" && /^label-[1-8]-s\d$/.test(n.name ?? ""));
  expect(inside.length).toBeGreaterThan(4);
  for (const n of inside)
    expect(textWidth(n.text, n.fontSize, n.bold), n.name).toBeLessThanOrEqual(
      bar(nodes, n.name!.replace("label", "bar")).w,
    );
});

/** "412" was a point too wide for its bar at 320x200, and "+156" lost half its 6 at 14pt: a white number has no slack. */
it("no number drawn inside a bar is wider than the bar, by as little as a point", () => {
  const ebit = [412, 38, 52, -14, -27, -61, -18, -33, -22, 9, 0];
  let inside = 0;
  for (const [width, height, fontSize] of [
    [320, 200, 10],
    [480, 300, 12],
    [480, 300, 14],
    [640, 360, 14],
  ])
    for (const k of [1, 3, 10]) {
      const nodes = buildChart({
        kind: "waterfall",
        width,
        height,
        data: { categories: ebit.map((_, i) => `D${i}`), series: [{ name: "EBIT", values: ebit.map((v) => v * k) }] },
        waterfall: { totalIndices: [0, 10] },
        decorations: { segmentLabels: true, categoryAxis: true, valueAxis: true },
        style: { fontSize },
      }).nodes;
      ebit.forEach((_, i) => {
        const [text, rect] = [label(nodes, `label-${i}`), bar(nodes, `bar-${i}`)];
        if (!text || text.y < rect.y - 1) return;
        inside++;
        expect(textWidth(text.text, text.fontSize, text.bold), `${text.text} at ${width}`).toBeLessThanOrEqual(rect.w);
      });
    }
  expect(inside).toBeGreaterThan(10);
});

it("CONTROL: a number that fits its bar stays in it", () => {
  const nodes = bridge([{ name: "v", values: [120, 15, -9, 0] }], [0, 3]);
  const [text, rect] = [label(nodes, "label-0"), bar(nodes, "bar-0")];
  expect(text.y).toBeGreaterThan(rect.y);
  expect(text.y + text.h).toBeLessThan(rect.y + rect.h);
});
