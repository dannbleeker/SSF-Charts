import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { RectNode } from "../src/core/scene";
import { overlappingPairs } from "./helpers/label-ink";

/**
 * Round 13 cleared a callout off the column totals only. The bubble also sat on a
 * boxplot's median label, a treemap tile's name and a value line's label (it is
 * pushed down to the top row by the clamp, where those live), and the sideways
 * move that cleared a total could land the bubble on the neighbouring column
 * (a 405x301 stack went 0 -> 121 pt2 over bars). The bubble now clears every
 * label it can, and never at the price of more cover over data marks.
 */
const C = (kind: string, w: number, h: number, cats: string[], series: unknown[], decorations: object) =>
  ({ kind, width: w, height: h, data: { categories: cats, series }, decorations }) as never;
const cats = (n: number) => Array.from({ length: n }, (_, i) => "C" + (i + 1));
const withCallout = (pairs: string[]) => pairs.filter((p) => /callout-text-/.test(p));
const calloutPairs = (cfg: never) => withCallout(overlappingPairs(buildChart(cfg), () => true));

/** The area of the bubble box over data marks (rects that are not bands, bubbles or legend chips). */
function bubbleOverMarks(cfg: never): number {
  const nodes = buildChart(cfg).nodes;
  const box = nodes.find((n) => n.name === "callout-box-0") as RectNode | undefined;
  if (!box) return 0;
  let a = 0;
  for (const m of nodes) {
    if (m.kind !== "rect" || /^(band|callout-box|legend|plot|bg|background)/.test(m.name ?? "")) continue;
    const w = Math.min(box.x + box.w, m.x + m.w) - Math.max(box.x, m.x);
    const h = Math.min(box.y + box.h, m.y + m.h) - Math.max(box.y, m.y);
    if (w > 0 && h > 0) a += w * h;
  }
  return a;
}

describe("a callout clears the fixed labels it landed on", () => {
  it("boxplot: median label (480x300, one category, two runs of [2])", () => {
    const cfg = C(
      "boxplot",
      480,
      300,
      ["C1"],
      [
        { name: "R1", values: [2] },
        { name: "R2", values: [2] },
      ],
      {
        callouts: [{ text: "Note this", category: 0, series: 1 }],
      },
    );
    expect(calloutPairs(cfg)).toEqual([]);
  });

  it("treemap: a tile's name (400x260, four tiles)", () => {
    const cfg = C("treemap", 400, 260, ["C1", "C3", "C4", "C5"], [{ name: "V", values: [79, 80, 67, 88] }], {
      callouts: [{ text: "Note this", category: 1 }],
    });
    expect(calloutPairs(cfg)).toEqual([]);
  });

  it("clustered: a value line's label (480x300, line at 120)", () => {
    const cfg = C("clustered", 480, 300, cats(6), [{ name: "S", values: [86, 22, 0, 27, 84, 33] }], {
      valueLines: [{ mode: "value", value: 120 }],
      callouts: [{ text: "Note this", category: 0 }],
    });
    expect(calloutPairs(cfg)).toEqual([]);
  });

  it("holds near those configs (sweep)", () => {
    const bad: string[] = [];
    for (const [w, h] of [
      [480, 300],
      [520, 320],
      [600, 340],
    ])
      for (const text of ["Note this", "A rather long callout label"]) {
        for (const cat of [0, 1]) {
          const tm = C("treemap", w - 80, h - 40, ["C1", "C3", "C4", "C5"], [{ name: "V", values: [79, 80, 67, 88] }], {
            callouts: [{ text, category: cat }],
          });
          for (const p of calloutPairs(tm)) bad.push(`treemap ${w}x${h} ${cat} ${p}`);
          const cl = C("clustered", w, h, cats(6), [{ name: "S", values: [86, 22, 0, 27, 84, 33] }], {
            valueLines: [{ mode: "value", value: 120 }],
            callouts: [{ text, category: cat }],
          });
          for (const p of calloutPairs(cl)) bad.push(`clustered ${w}x${h} ${cat} ${p}`);
        }
        const bp = C(
          "boxplot",
          w,
          h,
          ["C1"],
          [
            { name: "R1", values: [2] },
            { name: "R2", values: [2] },
          ],
          {
            callouts: [{ text, category: 0, series: 1 }],
          },
        );
        for (const p of calloutPairs(bp)) bad.push(`boxplot ${w}x${h} ${p}`);
      }
    expect(bad).toEqual([]);
  });
});

describe("a callout moved sideways never lands on more data than it started on", () => {
  const stacked = (w: number, h: number, category: number, text: string) =>
    C(
      "stacked",
      w,
      h,
      cats(5),
      [
        { name: "A", values: [75, 72, 85, 77, 76] },
        { name: "B", values: [78, 97, 99, 86, 16] },
      ],
      { grandTotal: true, totals: true, callouts: [{ text, category }] },
    );

  it("the reported 405x301 stack with a long callout on the first column", () => {
    expect(bubbleOverMarks(stacked(405, 301, 0, "A rather long callout label"))).toBeLessThanOrEqual(1);
  });

  it("is no worse than the same chart without the move, across frames (sweep)", () => {
    const bad: string[] = [];
    for (const w of [380, 405, 430, 480, 560])
      for (const h of [280, 301, 320])
        for (const category of [0, 2, 4])
          for (const text of ["Note this", "A rather long callout label"]) {
            // Without the clear: put the bubble at its first position by asking for a chart that has no totals to hit.
            const over = bubbleOverMarks(stacked(w, h, category, text));
            const plain = bubbleOverMarks(
              C(
                "stacked",
                w,
                h,
                cats(5),
                [
                  { name: "A", values: [75, 72, 85, 77, 76] },
                  { name: "B", values: [78, 97, 99, 86, 16] },
                ],
                { callouts: [{ text, category }] },
              ),
            );
            if (over > plain + 1)
              bad.push(`${w}x${h} cat=${category} "${text}" ${over.toFixed(0)} > ${plain.toFixed(0)}`);
          }
    expect(bad).toEqual([]);
  });
});
