import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { tightBox } from "../src/core/collide";
import type { ChartConfig } from "../src/core/types";
import type { TextNode } from "../src/core/scene";

const chart = (width: number, height: number, n: number, max?: number): ChartConfig => ({
  kind: "line",
  width,
  height,
  style: { fontSize: 10 },
  ...(max ? { scale: { max } } : {}),
  data: {
    categories: Array.from({ length: n }, (_, i) => `M${i}`),
    series: [{ name: "SMB", values: Array.from({ length: n }, (_, i) => [800, 1200, 1500, 2100, 2600, 3900][i % 6]) }],
  },
  decorations: { valueAxis: true, segmentLabels: true },
});
const numbers = (cfg: ChartConfig) =>
  buildChart(cfg).nodes.filter((n): n is TextNode => n.kind === "text" && /^label-0-/.test(n.name ?? ""));

/** Pairs of numbers that touch or stand closer than a sliver: "1,2001,500" is read as one number. */
function runTogether(labels: TextNode[]): string[] {
  const out: string[] = [];
  const boxes = labels.map(tightBox);
  for (let i = 0; i < boxes.length; i++)
    for (let j = i + 1; j < boxes.length; j++) {
      const [a, b] = [boxes[i], boxes[j]];
      if (a.x < b.x + b.w + 1 && b.x < a.x + a.w + 1 && a.y < b.y + b.h && b.y < a.y + a.h)
        out.push(`${labels[i].text}|${labels[j].text}`);
    }
  return out;
}

describe("the numbers along one line do not run into their neighbours", () => {
  for (const [w, h, n] of [
    [190, 150, 6],
    [480, 200, 24],
    [640, 200, 24],
  ])
    it(`${n} points on ${w} x ${h}`, () => {
      const labels = numbers(chart(w, h, n, 45_000));
      expect(labels).toHaveLength(n);
      expect(runTogether(labels)).toEqual([]);
    });

  it("puts the number at the foot of a dip under its point, clear of the neighbours' marks", () => {
    const cfg = chart(640, 360, 48);
    cfg.data.series[0].values = Array.from({ length: 48 }, (_, i) => 1000 + Math.round(300 * Math.sin(i / 2) + i * 3));
    const labels = numbers(cfg);
    const [a, b] = ["814", "812"].map((text) => labels.find((t) => t.text === text)!);
    expect(runTogether([a, b])).toEqual([]);
  });

  it("puts the number of a dip under its point, where both arms of the line would run through it", () => {
    const cfg = chart(480, 240, 10);
    cfg.data.series[0].values = Array.from({ length: 10 }, (_, i) => (i % 2 ? 1500 : 1200));
    const labels = numbers(cfg);
    const dips = labels.filter((t) => t.text === "1,200").map((t) => tightBox(t).y);
    const markers = buildChart(cfg).nodes.filter((m) => /^marker-0-/.test(m.name ?? ""));
    const lowest = Math.max(...markers.map((m) => ("cy" in m ? m.cy : "y" in m ? m.y : 0)));
    expect(dips).toHaveLength(5);
    for (const y of dips) expect(y).toBeGreaterThan(lowest);
  });

  it("still separates the rest where two dates stand on each other", () => {
    const at = (day: number) => new Date(Date.UTC(2024, 0, 1 + day)).toISOString().slice(0, 10);
    const cfg = chart(640, 200, 24, 45_000);
    cfg.data.categories = Array.from({ length: 24 }, (_, i) => at(i * 7));
    cfg.data.categories.splice(12, 0, at(11 * 7 + 1));
    cfg.data.series[0].values.splice(12, 0, 2000);
    const pairs = runTogether(numbers(cfg).filter((t) => !/-(9|1[0-4])$/.test(t.name!)));
    expect(pairs).toEqual([]);
  });

  it("costs nothing where the points stand closer than a digit", () => {
    const cfg = chart(100, 60, 1999);
    buildChart(chart(480, 200, 24));
    const start = performance.now();
    buildChart(cfg);
    // Half a minute before the pass was bounded; 50 ms on a quiet computer after.
    expect(performance.now() - start).toBeLessThan(8000);
  }, 60_000);

  it("moves nothing where the numbers have room", () => {
    const labels = numbers(chart(960, 400, 6));
    expect(new Set(labels.map((t) => t.valign))).toEqual(new Set(["bottom"]));
    expect(runTogether(labels)).toEqual([]);
  });
});
