/** A callout over a combo's number, an arrow from a missing log dot, a number under an overlapping column, a radial ring number. */
import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { segmentHitsBox } from "../src/core/collide";
import type { ChartConfig } from "../src/core/types";

type Node = { name?: string; text?: string; ry?: number; cy?: number; points?: { y: number }[] } & Record<
  "x" | "y" | "w" | "h" | "x1" | "y1" | "x2" | "y2",
  number
>;
const nodes = (cfg: unknown) => buildChart(cfg as ChartConfig).nodes as unknown as Node[];
const data = (categories: string[], ...series: object[]) => ({ categories, series });
const base = { width: 640, height: 360 };

describe("a callout on a combo's line", () => {
  it.each(["stacked", "clustered", "waterfall"])("stops short of the line's number over %s columns", (columns) => {
    const all = nodes({
      ...base,
      kind: "combo",
      combo: { columns },
      data: data(
        ["a", "b", "c", "d", "e"],
        { name: "x", values: [92, 14, 36, 97, 90] },
        {
          name: "L",
          values: [47, 87, 56, 79, 22],
          type: "line",
        },
      ),
      decorations: { segmentLabels: true, callouts: [{ text: "Launch", category: 0, series: 1 }] },
    });
    const tail = all.find((n) => n.name === "callout-tail-0");
    const number = all.find((n) => n.name === "combo-label-0-0")!;
    const ink = { x: number.x + number.w / 2 - 5, y: number.y + number.h * 0.25, w: 10, h: number.h * 0.5 };
    if (tail) expect(segmentHitsBox(tail.x1, tail.y1, tail.x2, tail.y2, ink)).toBe(false);
  });
});

describe("a difference arrow where the marks are points on a log scale", () => {
  it.each(["dot", "lollipop", "range"])("is not drawn from a zero that has no %s", (barStyle) => {
    for (const values of [
      [0, 50, 400],
      [400, 50, 0],
    ]) {
      const all = nodes({
        ...base,
        kind: "clustered",
        logScale: true,
        data: data(["a", "b", "c"], { name: "x", values }),
        decorations: { barStyle, difference: { from: 0, to: 2 } },
      });
      expect(all.filter((n) => /^diff-/.test(n.name ?? ""))).toEqual([]);
    }
  });

  it("nor a growth arrow down to one, with no series named", () => {
    const all = nodes({
      ...base,
      kind: "line",
      logScale: true,
      data: data(["2020", "2021", "2022"], { name: "x", values: [100, 50, 0] }),
      decorations: { cagr: { from: 0, to: 2 } },
    });
    expect(all.filter((n) => /^cagr-/.test(n.name ?? ""))).toEqual([]);
  });
});

describe("a clustered combo with overlap", () => {
  it("never moves a column's number under the next bar", () => {
    const all = nodes({
      ...base,
      kind: "combo",
      overlap: 30,
      combo: { columns: "clustered" },
      data: data(
        ["Nordics", "Benelux", "South", "Other"],
        { name: "APAC", values: [88, 85, 28, 68] },
        { name: "Core", values: [72, 27, 22, 57] },
        { name: "North", values: [32, 30, 38, 39] },
        { name: "Margin %", values: [22, 14, 13, 43], type: "line" },
      ),
      decorations: { segmentLabels: true },
    });
    for (let c = 0; c < 4; c++)
      for (let si = 0; si < 2; si++) {
        const label = all.find((n) => n.name === `label-${si}-${c}`);
        const front = all.find((n) => n.name === `seg-${si + 1}-${c}`)!;
        if (label) expect(label.x + label.w / 2, `label-${si}-${c}`).toBeLessThan(front.x);
      }
  });
});

describe("a radial ring's number", () => {
  const months = ["January", "February", "March", "April", "May", "June", "July", "August"];
  it.each([
    [true, 8, 480, 300, 14],
    [true, 7, 300, 300, 18],
    [false, 8, 300, 300, 24],
  ])("stays by its own ring or is left out (bars %s, %i months)", (bars, k, width, height, fontSize) => {
    const all = nodes({
      kind: "radar",
      radar: { bars },
      width,
      height,
      style: { fontSize },
      data: data(months.slice(0, k), {
        name: "s",
        values: months.slice(0, k).map((_, i) => 4e6 * (3 + ((i * 7) % 9))),
      }),
    });
    // Where each ring crosses the 12 o'clock spoke: a circle's top, or a web's first corner.
    const top = (n: Node) => (n.points ? n.points[0].y : n.cy! - n.ry!);
    const rings = all.filter((n) => /^grid-\d/.test(n.name ?? ""));
    expect(rings.length).toBeGreaterThan(1);
    const gap = Math.abs(top(rings[1]) - top(rings[0]));
    for (const t of all.filter((n) => /^tick-\d+$/.test(n.name ?? ""))) {
      const ring = rings.find((n) => n.name === `grid-${t.name!.slice(5)}`)!;
      expect(Math.abs(t.y + t.h / 2 - top(ring)), t.text).toBeLessThanOrEqual(gap / 2 + 0.01);
    }
  });
});

describe("a sideways clustered combo", () => {
  const rows = (names: string[], values: number[][], line: number[]) => [
    ...names.map((name, i) => ({ name, values: values[i] })),
    { name: "L", values: line, type: "line" },
  ];
  it("keeps every line number over bars below zero", () => {
    const all = nodes({
      ...base,
      kind: "combo",
      horizontal: true,
      combo: { columns: "clustered" },
      data: data(
        ["a", "b", "c", "d"],
        ...rows(
          ["A", "B", "C"],
          [
            [-88, -85, -28, -68],
            [-72, -27, -22, -57],
            [-32, -30, -38, -39],
          ],
          [-41, -52, -70, -29],
        ),
      ),
      decorations: { segmentLabels: true },
    });
    expect(all.filter((n) => /^combo-label-/.test(n.name ?? "")).map((n) => n.text)).toEqual([
      "-41",
      "-52",
      "-70",
      "-29",
    ]);
  });

  it.each(["sheet", "reverse", "ascending", "descending"])(
    "keeps a column's number off the bar over it (%s order, either sign)",
    (segmentOrder) => {
      for (const sign of [1, -1]) {
        const all = nodes({
          width: 800,
          height: 240,
          kind: "combo",
          horizontal: true,
          overlap: 57,
          segmentOrder,
          combo: { columns: "clustered" },
          data: data(
            ["a", "b", "c", "d"],
            ...rows(
              ["s0", "s1"],
              [[28, 37, 35, 46].map((v) => v * sign), [84, 47, 26, 38].map((v) => v * sign)],
              [18, 79, 7, 19].map((v) => v * sign),
            ),
          ),
          decorations: { segmentLabels: true },
        });
        // Later drawn lies on top: no number's middle is inside a bar drawn after its own.
        const bars = all.filter((n) => /^seg-/.test(n.name ?? ""));
        for (const [i, bar] of bars.entries()) {
          const label = all.find((n) => n.name === `label-${bar.name!.slice(4)}`);
          if (!label) continue;
          const [x, y] = [label.x + label.w / 2, label.y + label.h / 2];
          for (const over of bars.slice(i + 1))
            expect(
              x > over.x && x < over.x + over.w && y > over.y && y < over.y + over.h,
              `${sign} ${label.name}`,
            ).toBe(false);
        }
      }
    },
  );
});

describe("a ring number on a scale below zero", () => {
  it("stays by its own ring or is left out", () => {
    const names = ["Sales", "Marketing", "Research and development", "Operations", "Customer service", "Finance"];
    const all = nodes({
      kind: "radar",
      width: 240,
      height: 180,
      style: { fontSize: 14 },
      data: data([...names, "Human resources", "Legal"], {
        name: "Gap",
        values: [-13500000, -36000000, -26357143, -16714286, -39214286, -29571429, -19928571, -42428571],
      }),
    });
    const top = (n: Node) => (n.points ? n.points[0].y : n.cy! - n.ry!);
    const rings = all.filter((n) => /^grid-/.test(n.name ?? ""));
    const gap = Math.abs(top(rings[1]) - top(rings[0]));
    for (const t of all.filter((n) => /^tick--/.test(n.name ?? ""))) {
      const ring = rings.find((n) => n.name === `grid-${t.name!.slice(5)}`)!;
      expect(Math.abs(t.y + t.h / 2 - top(ring)), t.text).toBeLessThanOrEqual(gap / 2 + 0.01);
    }
  });
});

describe("an upright clustered combo in reverse Segment order", () => {
  it("never moves a column's number under the bar drawn over it", () => {
    const all = nodes({
      ...base,
      kind: "combo",
      overlap: 30,
      segmentOrder: "reverse",
      combo: { columns: "clustered" },
      data: data(
        ["Nordics", "Benelux", "South", "Other"],
        { name: "APAC", values: [88, 85, 28, 68] },
        { name: "Core", values: [72, 27, 22, 57] },
        { name: "North", values: [32, 30, 38, 39] },
        { name: "Margin %", values: [22, 14, 13, 43], type: "line" },
      ),
      decorations: { segmentLabels: true },
    });
    const bars = all.filter((n) => /^seg-/.test(n.name ?? ""));
    for (const [i, bar] of bars.entries()) {
      const label = all.find((n) => n.name === `label-${bar.name!.slice(4)}`);
      if (!label) continue;
      const x = label.x + label.w / 2;
      for (const over of bars.slice(i + 1))
        if (over.name!.split("-")[2] === bar.name!.split("-")[2])
          expect(x > over.x && x < over.x + over.w, label.name).toBe(false);
    }
  });
});
