import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { textWidth } from "../src/core/scene";
import type { SceneNode } from "../src/core/scene";

/**
 * DEGENERATE GEOMETRY: NEGATIVE SIZES, ARROWS THAT CLAIM NOTHING, ARROWS OFF THE CHART.
 *
 *  (a) a heatmap's row/column total strips went NEGATIVE when each cell was under
 *      a point wide (`cw - 1`), which is an invalid shape in a .pptx;
 *  (b) a CAGR arrow was drawn under a caption reading "CAGR n/a" (on a mekko of
 *      zeros its head sat off the left edge);
 *  (c) small multiples put a callout, a difference caption, a value-line label
 *      past the canvas on the panels at its edge;
 *  (d) a sparkline's difference arrow pointing back at an earlier category drew
 *      its level line 20 to 150pt past the right edge.
 */

const cats = (n: number) => Array.from({ length: n }, (_, i) => "C" + (i + 1));
const nodesOf = (cfg: any): SceneNode[] => buildChart(cfg).nodes;

/** Extent of a node's drawn ink along x/y, enough for the shapes these decorations are made of. */
function extent(n: SceneNode): { x0: number; y0: number; x1: number; y1: number } | null {
  const a = n as unknown as Record<string, number>;
  if (n.kind === "rect") return { x0: a.x, y0: a.y, x1: a.x + a.w, y1: a.y + a.h };
  if (n.kind === "line")
    return { x0: Math.min(a.x1, a.x2), y0: Math.min(a.y1, a.y2), x1: Math.max(a.x1, a.x2), y1: Math.max(a.y1, a.y2) };
  if (n.kind === "arrowhead") {
    // The triangle: tip at (x, y), base 1.8 * size back along the angle, 0.7 * size either side.
    const r = (a.angle * Math.PI) / 180;
    const vs = [
      [0, 0],
      [-1.8 * a.size, -0.7 * a.size],
      [-1.8 * a.size, 0.7 * a.size],
    ].map(([px, py]) => ({
      x: a.x + px * Math.cos(r) - py * Math.sin(r),
      y: a.y + px * Math.sin(r) + py * Math.cos(r),
    }));
    return {
      x0: Math.min(...vs.map((v) => v.x)),
      y0: Math.min(...vs.map((v) => v.y)),
      x1: Math.max(...vs.map((v) => v.x)),
      y1: Math.max(...vs.map((v) => v.y)),
    };
  }
  if (n.kind === "text") {
    const w = textWidth(n.text, n.fontSize, n.bold);
    const x = n.align === "right" ? n.x + n.w - w : n.align === "center" ? n.x + (n.w - w) / 2 : n.x;
    const base =
      n.valign === "top"
        ? n.y + n.fontSize
        : n.valign === "bottom"
          ? n.y + n.h - n.fontSize * 0.25
          : n.y + n.h / 2 + n.fontSize * 0.36;
    return { x0: x, y0: base - n.fontSize * 0.8, x1: x + w, y1: base + n.fontSize * 0.21 };
  }
  return null;
}

describe("a heatmap's total strips never have a negative size", () => {
  it("sweeps frames, row and column counts, blank and filled data", () => {
    const bad: string[] = [];
    for (const [w, h] of [
      [60, 40],
      [120, 80],
      [200, 150],
    ])
      for (const nr of [1, 3, 9, 30])
        for (const nc of [3, 20, 40])
          for (const totals of ["row", "column", "both"] as const)
            for (const blank of [false, true]) {
              const rows = Array.from({ length: nr }, (_, r) => ({
                name: "R" + r,
                values: Array.from({ length: nc }, (_, c) => (blank ? null : 10 + ((r * 7 + c * 3) % 20))),
              }));
              const nodes = nodesOf({
                kind: "heatmap",
                width: w,
                height: h,
                data: { categories: cats(nc), series: rows },
                decorations: {},
                heatmap: { totals },
              });
              for (const n of nodes as unknown as Record<string, unknown>[])
                for (const k of ["w", "h"])
                  if (typeof n[k] === "number" && (n[k] as number) < 0)
                    bad.push(`${w}x${h} ${nr}x${nc} ${totals} blank=${blank}: ${String(n.name)}.${k}=${n[k]}`);
            }
    expect(bad).toEqual([]);
  });
});

describe("a CAGR that is n/a draws no arrow", () => {
  it("a mekko of zeros has no arrow or head", () => {
    const nodes = nodesOf({
      kind: "mekko",
      width: 480,
      height: 300,
      data: {
        categories: cats(3),
        series: [
          { name: "A", values: [0, 0, 0] },
          { name: "B", values: [0, 0, 0] },
        ],
      },
      decorations: { cagr: { from: 0, to: 2 } },
    });
    expect(nodes.filter((n) => n.name === "cagr-line" || n.name === "cagr-head")).toEqual([]);
  });

  it("no kind pairs 'CAGR n/a' with an arrow, and no arrow head is off the chart", () => {
    const bad: string[] = [];
    for (const kind of ["stacked", "clustered", "mekko", "line", "area", "waterfall", "stacked100"] as const)
      for (const values of [
        [0, 0, 0],
        [-5, 3, 9],
        [4, 0, 8],
        [10, 20, 30],
      ]) {
        const nodes = nodesOf({
          kind,
          width: 480,
          height: 300,
          data: {
            categories: cats(3),
            series: [
              { name: "A", values },
              { name: "B", values },
            ],
          },
          decorations: { cagr: { from: 0, to: 2 } },
        });
        const na = nodes.some((n) => n.kind === "text" && n.text === "CAGR n/a");
        const arrow = nodes.some((n) => n.name === "cagr-line" || n.name === "cagr-head");
        if (na && arrow) bad.push(`${kind} ${JSON.stringify(values)}: arrow under "CAGR n/a"`);
        for (const n of nodes) {
          const e = n.name === "cagr-head" ? extent(n) : null;
          if (e && (e.x0 < -0.5 || e.x1 > 480.5)) bad.push(`${kind} ${JSON.stringify(values)}: head off the chart`);
        }
      }
    expect(bad).toEqual([]);
  });
});

describe("small multiples stay inside the canvas", () => {
  it("sweeps frames, panel counts and the decorations that overshot", () => {
    const bad: string[] = [];
    const decors = [
      {},
      { callouts: [{ text: "Note", category: 1 }] },
      { difference: { from: 0, to: 2 } },
      { valueLines: [{ value: 15, label: "VL" }] },
      { cagr: { from: 0, to: 2 } },
      { totals: true, valueAxis: true, categoryAxis: true },
    ];
    for (const kind of ["line", "area", "stacked", "clustered"] as const)
      for (const [w, h] of [
        [120, 80],
        [200, 150],
        [600, 150],
        [480, 300],
      ])
        for (const ns of [5, 7, 9])
          for (const decorations of decors) {
            const nodes = nodesOf({
              kind,
              width: w,
              height: h,
              data: {
                categories: cats(4),
                series: Array.from({ length: ns }, (_, i) => ({ name: "S" + i, values: [10 + i, 20, 15 + i, 25] })),
              },
              decorations,
              multiples: {},
            });
            for (const n of nodes) {
              const e = extent(n);
              if (e && Math.max(-e.x0, -e.y0, e.x1 - w, e.y1 - h) > 0.5)
                bad.push(`${kind} ${w}x${h} n=${ns} ${JSON.stringify(decorations)}: ${n.name}`);
            }
          }
    expect(bad).toEqual([]);
  });
});

describe("a sparkline's difference arrow stays on the chart", () => {
  it("line and area, either direction, any series index, nothing past the frame", () => {
    const bad: string[] = [];
    for (const kind of ["line", "area"] as const)
      for (const series of [undefined, 0, 5, -1])
        for (const [w, h] of [
          [120, 40],
          [480, 300],
          [600, 150],
        ])
          for (const nc of [2, 5, 12])
            for (const [from, to] of [
              [0, nc - 1],
              [nc - 1, 0],
            ]) {
              const nodes = nodesOf({
                kind,
                width: w,
                height: h,
                data: { categories: cats(nc), series: [{ name: "S", values: cats(nc).map((_, c) => 10 + c * 3) }] },
                decorations: { sparkline: true, difference: { from, to, series } },
              });
              for (const n of nodes) {
                if (!/^diff-/.test(n.name ?? "")) continue;
                const e = extent(n);
                if (e && e.x1 > w + 0.5)
                  bad.push(
                    `${kind} ${w}x${h} nc=${nc} ${from}->${to} s=${series}: ${n.name} +${(e.x1 - w).toFixed(1)}`,
                  );
              }
            }
    expect(bad).toEqual([]);
  });
});
