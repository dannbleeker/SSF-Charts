import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { keepInCanvas } from "../src/core/multiples-fit";
import type { TextNode } from "../src/core/scene";
import { overlappingPairs } from "./helpers/label-ink";

/**
 * `keepInCanvas` dropped a lone text whose ESTIMATED ink left the canvas at the head
 * or foot by any amount, and the estimate is a width/em model good to about a point.
 * On a chart of seven or more one-column panels in a frame ~150 pt tall that took
 * whole rows of value labels (414x154, seven panels of one category: the lower
 * panels lost their label). A label that overshoots by a point or less is moved in
 * by what it overshoots instead; a real overflow is still dropped.
 */
const line = (w: number, h: number, series: number, cats: number) =>
  ({
    kind: "line",
    width: w,
    height: h,
    multiples: { columns: 1 },
    data: {
      categories: Array.from({ length: cats }, (_, i) => "C" + i),
      series: Array.from({ length: series }, (_, s) => ({
        name: "S" + s,
        values: Array.from({ length: cats }, (_, i) => 10 + ((s * 7 + i * 13) % 80)),
      })),
    },
  }) as never;

const labelsPerPanel = (cfg: never): number[] => {
  const counts = new Map<number, number>();
  for (const n of buildChart(cfg).nodes) {
    const m = /^p(\d+)-label-/.exec(n.name ?? "");
    if (m && n.kind === "text") counts.set(+m[1], (counts.get(+m[1]) ?? 0) + 1);
  }
  return [...counts.entries()].sort((a, b) => a[0] - b[0]).map(([, c]) => c);
};

const text = (y: number): TextNode => ({
  kind: "text",
  x: 10,
  y,
  w: 40,
  h: 12,
  text: "42",
  fontSize: 10,
  color: "#000",
  align: "center",
  valign: "middle",
  name: "p6-label-0-0",
});

describe("keepInCanvas and a lone label a hair past the foot", () => {
  it("keeps one that overshoots by a point or less, inside the canvas", () => {
    const base = 100 - (12 / 2 + 0.36 * 10 + 0.21 * 10); // middle-valigned: the ink bottom lands exactly on the canvas edge
    for (const over of [0.05, 0.4, 1]) {
      const out = keepInCanvas([text(base + over)], 200, 100);
      expect(out.length, `overshoot ${over}`).toBe(1);
      expect((out[0] as TextNode).y).toBeLessThan(base + over);
    }
  });

  it("still drops one that is well past it", () => {
    expect(keepInCanvas([text(120)], 200, 100)).toEqual([]);
  });
});

describe("a row of one-category panels keeps every panel's value label", () => {
  it("the reported frame: 414x154, seven panels", () => {
    expect(labelsPerPanel(line(414, 154, 7, 1))).toEqual([1, 1, 1, 1, 1, 1, 1]);
  });

  it("holds near it (sweep): no panel loses a label another panel keeps, none lands on text", () => {
    const bad: string[] = [];
    for (const w of [414, 420, 432, 439, 450])
      for (const h of [150, 152, 154, 156])
        for (const series of [7, 8])
          for (const cats of [1, 2, 3]) {
            const cfg = line(w, h, series, cats);
            const per = labelsPerPanel(cfg);
            if (new Set(per).size > 1) bad.push(`${w}x${h} n${series} cats${cats}: ${per.join(",")}`);
            for (const p of overlappingPairs(buildChart(cfg), (a, b) => /label-/.test(a + b)))
              bad.push(`${w}x${h} n${series} cats${cats}: ${p}`);
          }
    expect(bad).toEqual([]);
  });
});

describe("the frames where a bottom row used to lose its labels", () => {
  // Found by sweep: at each of these the stock engine drew fewer value labels in some panels
  // than there are categories, for a sub-point overshoot of the ink estimate.
  const found: [number, number, number, number][] = [
    [489, 127, 6, 4],
    [414, 128, 6, 4],
    [414, 154, 7, 1],
    [439, 152, 7, 3],
    [493, 155, 7, 3],
    [443, 149, 7, 4],
    [497, 171, 8, 4],
    [435, 154, 7, 2],
    [439, 128, 6, 1],
    [438, 198, 9, 4],
  ];
  for (const [w, h, n, cats] of found)
    it(`${w}x${h}, ${n} panels of ${cats} categories keeps every label`, () => {
      expect(labelsPerPanel(line(w, h, n, cats))).toEqual(Array(n).fill(cats));
    });
});
