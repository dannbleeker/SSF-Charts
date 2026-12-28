import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig, ChartKind } from "../src/core/types";
import { tightBox } from "../src/core/collide";
import { overlappingPairs } from "./helpers/label-ink";

/**
 * The grand total hangs in the totals row at the right edge, and the last
 * column's own total sits in the same row. When the last column is also the
 * tallest that total cannot be nudged up (the canvas ends), so the two were
 * printed through each other: 12 stacked columns at 480x300 shared 12.6 pt2
 * between "98" and "675". The grand total now steps left to clear whatever it
 * still covers.
 */

const cats = (n: number) => Array.from({ length: n }, (_, i) => "C" + (i + 1));
const rising = (n: number, step: number) => Array.from({ length: n }, (_, i) => 10 + step * i);
const stacked = (width: number, height: number, n: number, step: number, kind: ChartKind = "stacked"): ChartConfig =>
  ({
    kind,
    width,
    height,
    data: {
      categories: cats(n),
      series: [
        { name: "A", values: rising(n, step) },
        { name: "B", values: rising(n, step).map((v) => v / 2) },
      ],
    },
    decorations: { totals: true, grandTotal: true },
  }) as ChartConfig;

const grandPairs = (cfg: ChartConfig) =>
  overlappingPairs(buildChart(cfg), (a, b) => a === "grand-total" || b === "grand-total");

describe("grand total against the last column's total", () => {
  it("the reported chart: 12 rising columns at 480x300", () => {
    expect(grandPairs(stacked(480, 300, 12, 5))).toEqual([]);
  });

  it("holds over sizes, category counts and slopes, stacked and clustered", () => {
    const sizes = [
      [480, 300],
      [640, 400],
      [800, 450],
      [960, 540],
      [1200, 675],
      [1600, 900],
    ];
    const bad: string[] = [];
    for (const kind of ["stacked", "clustered"] as ChartKind[])
      for (const [w, h] of sizes)
        for (const n of [4, 6, 8, 10, 12, 16, 20])
          for (const step of [1, 5, 20])
            for (const p of grandPairs(stacked(w, h, n, step, kind)))
              bad.push(`${kind} ${w}x${h} n=${n} step=${step}: ${p}`);
    expect(bad).toEqual([]);
  });

  it("leaves the grand total at the right edge when nothing is under it", () => {
    const flat = stacked(960, 540, 4, 0);
    const scene = buildChart(flat);
    const grand = scene.nodes.find((n) => n.name === "grand-total") as { x: number; w: number };
    const plotRight = Math.max(
      ...scene.nodes
        .filter((n) => /^total-/.test(n.name ?? ""))
        .map((n) => (n as { x: number; w: number }).x + (n as { x: number; w: number }).w),
    );
    expect(grand.x + grand.w).toBeGreaterThanOrEqual(plotRight - 1);
  });

  it("keeps the grand total on the canvas when it moves", () => {
    const scene = buildChart(stacked(480, 300, 12, 5));
    const grand = scene.nodes.find((n) => n.name === "grand-total") as { x: number };
    expect(grand.x).toBeGreaterThanOrEqual(0);
  });
});

it("keeps a space to a Pareto's last share, or the two read as one number", () => {
  for (const height of [270, 300, 540]) {
    const scene = buildChart({
      kind: "clustered",
      width: 480,
      height,
      style: { fontSize: 12 },
      pareto: true,
      data: { categories: ["A", "B", "C", "D", "E"], series: [{ name: "Cost", values: [90, 60, 40, 25, 15] }] },
      decorations: { totals: true, grandTotal: true, seriesLabels: true },
    });
    const text = (find: (t: string) => boolean) => {
      const node = scene.nodes.find((n) => n.kind === "text" && find(`${n.name}|${n.text}`));
      if (node?.kind !== "text") throw new Error("not drawn");
      return tightBox(node);
    };
    const grand = text((t) => t.startsWith("grand-total|"));
    const last = text((t) => t.endsWith("|100%"));
    const apart = Math.max(last.x - grand.x - grand.w, grand.x - last.x - last.w);
    const over = Math.max(last.y - grand.y - grand.h, grand.y - last.y - last.h);
    expect(apart > 4 || over > 0, `${height}: ${apart} apart`).toBe(true);
  }
});

it("columns of one height leave no place in the row: the grand total stands in a line over them", () => {
  const bad: string[] = [];
  for (const kind of ["stacked", "clustered"] as const)
    for (const title of [undefined, "Title"])
      for (const [w, h] of [
        [300, 600],
        [400, 300],
        [300, 300],
      ])
        for (const n of [7, 12]) {
          const { nodes } = buildChart({ ...stacked(w, h, n, 0, kind), title });
          const box = (name: string) => {
            const node = nodes.find((t) => t.name === name);
            return node?.kind === "text" ? tightBox(node) : undefined;
          };
          const [grand, last] = [box("grand-total"), box(`total-${n - 1}`)];
          if (!grand || !last) bad.push(`${kind} ${title} ${w}x${h} ${n}: not drawn`);
          // Over the column's own total, never between it and the column, or clear of it to the side.
          else if (grand.y + grand.h > last.y && Math.max(grand.x - last.x - last.w, last.x - grand.x - grand.w) < 1.9)
            bad.push(`${kind} ${title} ${w}x${h} ${n}`);
        }
  expect(bad).toEqual([]);
});
