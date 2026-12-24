import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { waterfallChain } from "../src/core/layout/waterfall";
import { tightBox } from "../src/core/collide";
import type { ChartConfig } from "../src/core/types";

const pct = (decorations: ChartConfig["decorations"]): ChartConfig =>
  ({
    kind: "stacked100",
    width: 480,
    height: 300,
    title: "Fordeling af omkostninger",
    data: {
      categories: ["2022", "2023", "2024"],
      series: [
        { name: "Personale", values: [52, 50, 49] },
        { name: "Marketing", values: [14, 16, 18] },
        { name: "IT", values: [12, 13, 15] },
      ],
    },
    decorations,
  }) as ChartConfig;

const get = (c: ChartConfig, name: string) => buildChart(c).nodes.find((n) => n.name === name);

describe("a CAGR arrow over a 100% stack", () => {
  it.each([false, true])("has room for its caption at the full font (with a difference arrow: %s)", (diff) => {
    const c = pct({ cagr: { from: 0, to: 2 }, ...(diff ? { difference: { from: 0, to: 2 } } : {}) });
    const cap = get(c, "cagr-label");
    const l = get(c, "cagr-line");
    const title = get(c, "title");
    if (cap?.kind !== "text" || l?.kind !== "line" || title?.kind !== "text") throw new Error("missing");
    expect(cap.fontSize).toBe(10);
    expect(tightBox(cap).y + tightBox(cap).h).toBeLessThanOrEqual(Math.min(l.y1, l.y2));
    expect(tightBox(cap).y).toBeGreaterThanOrEqual(title.fontSize * 1.21);
  });
});

describe("a CAGR arrow over a line chart", () => {
  const c = {
    kind: "line",
    width: 480,
    height: 300,
    title: "Index over time",
    data: {
      categories: ["2020", "2021", "2022", "2023", "2024"],
      series: [{ name: "Index", values: [12, 15, 22, 28, 60] }],
    },
    decorations: { cagr: { from: 0, to: 4 } },
  } as ChartConfig;
  it("keeps its head and its start off the point labels at its two ends", () => {
    const head = get(c, "cagr-head");
    const l = get(c, "cagr-line");
    const last = get(c, "label-0-4");
    const first = get(c, "label-0-0");
    if (head?.kind !== "arrowhead" || l?.kind !== "line" || last?.kind !== "text" || first?.kind !== "text")
      throw new Error("missing");
    expect(head.y + 4).toBeLessThanOrEqual(tightBox(last).y);
    expect(l.y1 + 4).toBeLessThanOrEqual(tightBox(first).y);
  });
});

describe("a waterfall's opening total", () => {
  const wf = (values: (number | null)[], totalIndices: number[]): ChartConfig =>
    ({
      kind: "waterfall",
      width: 480,
      height: 300,
      data: { categories: ["Opening", "Price", "Volume", "Cost", "Closing"], series: [{ name: "EBITDA", values }] },
      waterfall: { totalIndices },
    }) as ChartConfig;
  it("draws a value typed on a total at index 0 as the opening level, and every later total carries it", () => {
    const bars = waterfallChain(wf([40, 10, -5, -8, null], [0, 4]));
    expect(bars[0]).toMatchObject({ isTotal: true, value: 40, level: 40 });
    expect(bars[4].value).toBe(37);
    const bar = get(wf([40, 10, -5, -8, null], [0, 4]), "bar-0");
    expect(bar?.kind === "rect" && bar.h).toBeGreaterThan(50);
  });
  it("is still an empty total when nothing is typed, and a mid-chain total still ignores a typed value", () => {
    expect(waterfallChain(wf([null, 10, -5, -8, null], [0, 4]))[0].value).toBe(0);
    expect(waterfallChain(wf([40, 10, 99, -8, null], [0, 2]))[2].value).toBe(50);
  });
});

describe("labelOffsets on a callout's sentence", () => {
  it("moves the box and the start of the tail with it, and leaves the tip on the mark", () => {
    const base = {
      kind: "clustered",
      width: 480,
      height: 300,
      data: { categories: ["A", "B"], series: [{ name: "S", values: [30, 50] }] },
      decorations: { callouts: [{ text: "Note", category: 1 }] },
    } as ChartConfig;
    const moved = { ...base, labelOffsets: { "callout-text-0": { dx: 30, dy: 12 } } } as ChartConfig;
    const box0 = get(base, "callout-box-0");
    const box1 = get(moved, "callout-box-0");
    const txt0 = get(base, "callout-text-0");
    const txt1 = get(moved, "callout-text-0");
    const tail0 = get(base, "callout-tail-0");
    const tail1 = get(moved, "callout-tail-0");
    if (box0?.kind !== "rect" || box1?.kind !== "rect" || txt0?.kind !== "text" || txt1?.kind !== "text")
      throw new Error("x");
    if (tail0?.kind !== "line" || tail1?.kind !== "line") throw new Error("tail");
    expect(txt1.x - txt0.x).toBe(30);
    expect(box1.x - box0.x).toBe(30);
    expect(box1.y - box0.y).toBe(12);
    expect(tail1.x1 - tail0.x1).toBe(30);
    expect(tail1.x2).toBe(tail0.x2);
  });
});
