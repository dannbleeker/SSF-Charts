import { describe, expect, it } from "vitest";
import { readFileSync } from "node:fs";
import { buildChart } from "../src/core/chart";
import { contrastRatio } from "../src/core/color";
import { overlaps, tightBox } from "../src/core/collide";
import { lineMeetsBox } from "../src/core/layout/line-labels";
import type { LineNode, RectNode, SceneNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

const nodesOf = (cfg: unknown) => buildChart(cfg as ChartConfig).nodes;
const texts = (nodes: SceneNode[], name: RegExp) =>
  nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text && name.test(n.name ?? ""));
const linesOf = (nodes: SceneNode[], name: RegExp) =>
  nodes.filter((n): n is LineNode => n.kind === "line" && name.test(n.name ?? ""));

const quarters = ["Q1", "Q2", "Q3", "Q4", "Q5", "Q6"];

describe("a waterfall's gap to its target in narrow panels", () => {
  const first = quarters.map((_, j) => 20 + ((j * 13) % 40));
  const target = first.map((_, j) => Math.round(first.slice(0, j + 1).reduce((a, b) => a + b) * 1.1));
  const nodes = nodesOf({
    kind: "waterfall",
    width: 480,
    height: 300,
    title: "Bridge by region",
    multiples: {},
    waterfall: { totalIndices: [5] },
    data: {
      categories: quarters,
      series: [
        ...Array.from({ length: 6 }, (_, i) => ({
          name: `S${i}`,
          values: quarters.map((_, j) => 20 + ((i * 7 + j * 13) % 40)),
        })),
        { name: "Target", values: target },
      ],
    },
  });

  it("is printed over the total's number, not through it", () => {
    const gaps = texts(nodes, /^p\d-target-gap-label-5$/);
    expect(gaps).toHaveLength(6);
    for (const gap of gaps) {
      const total = texts(nodes, new RegExp(`^${gap.name!.slice(0, 2)}-label-5$`))[0];
      expect(overlaps(tightBox(gap), tightBox(total)), `${gap.text} on ${total.text}`).toBe(false);
    }
  });
});

describe("a Target tick across a bar", () => {
  const struck = (cfg: object) => {
    const nodes = nodesOf({ width: 480, height: 300, ...cfg });
    const ticks = linesOf(nodes, /^target-/);
    return texts(nodes, /^label-/).filter((t) => ticks.some((l) => lineMeetsBox(l, tightBox(t))));
  };
  const data = (values: number[], target: number[]) => ({
    categories: quarters.slice(0, values.length),
    series: [
      { name: "Actual", values },
      { name: "Target", values: target },
    ],
  });

  it.each(["stacked", "clustered"])("does not run through the bar's own number (%s, upright and sideways)", (kind) => {
    for (const horizontal of [false, true])
      expect(struck({ kind, horizontal, data: data([40, 22, 30], [20, 12, 15]) }).map((t) => t.text)).toEqual([]);
  });

  it("a number neither part of a short bar holds goes past the end of the bar", () => {
    const small = { kind: "clustered", width: 240, height: 160, data: data([11, 82, 41, 48], [6, 52, 22, 40]) };
    for (const horizontal of [false, true]) expect(struck({ ...small, horizontal }).map((t) => t.text)).toEqual([]);
    const nodes = nodesOf(small);
    const [number] = texts(nodes, /^label-0-0$/);
    const bar = nodes.find((n): n is RectNode => n.kind === "rect" && n.name === "seg-0-0")!;
    expect(tightBox(number).y + tightBox(number).h).toBeLessThan(bar.y);
    expect(number.color).not.toBe("#ffffff");
  });

  it("a number that leaves its bar keeps clear of the error whisker and of a value line there", () => {
    const rows = data([11, 82, 41, 48], [6, 52, 22, 40]);
    const whisker = { ...rows, series: [...rows.series, { name: "Error", values: [4, 6, 5, 3] }] };
    for (const horizontal of [false, true])
      for (const cfg of [
        { kind: "clustered", horizontal, width: 240, height: 160, data: whisker },
        {
          kind: "clustered",
          horizontal,
          width: 240,
          height: 160,
          data: rows,
          decorations: { valueLines: [{ value: 15 }] },
        },
      ]) {
        const nodes = nodesOf(cfg);
        const [number] = texts(nodes, /^label-0-0$/);
        const lines = linesOf(nodes, /^(error|value-line|target)-/);
        expect(lines.length).toBeGreaterThanOrEqual(4);
        const b = tightBox(number);
        const digits = { ...b, y: b.y + b.h * 0.2, h: b.h * 0.6 };
        expect(lines.filter((l) => lineMeetsBox(l, digits)).map((l) => l.name)).toEqual([]);
      }
  });

  it("on the very edge of a band is drawn in an ink that reads on the band and on the dark slide", () => {
    for (const horizontal of [false, true]) {
      const nodes = nodesOf({
        kind: "clustered",
        horizontal,
        width: 480,
        height: 300,
        style: { background: "#1a1a1a", text: "#f2f2f2" },
        data: data([42, 48], [50, 55]),
        decorations: { bands: [{ axis: "y", from: 0, to: 55, color: "#efeee8" }] },
      });
      const [, edge] = linesOf(nodes, /^target-/);
      for (const ground of ["#efeee8", "#1a1a1a"]) expect(contrastRatio(edge.stroke, ground)).toBeGreaterThan(2);
    }
  });

  it("the number stays inside its bar, and one the tick does not touch stays in the middle", () => {
    const nodes = nodesOf({ kind: "stacked", width: 480, height: 300, data: data([40, 40], [20, 38]) });
    const [moved, still] = texts(nodes, /^label-0-/).map(tightBox);
    const bars = nodes.filter((n): n is RectNode => n.kind === "rect" && /^seg-0-/.test(n.name ?? ""));
    expect(moved.y).toBeGreaterThanOrEqual(bars[0].y);
    expect(moved.y + moved.h).toBeLessThanOrEqual(bars[0].y + bars[0].h);
    expect(still.y + still.h / 2).toBeCloseTo(bars[1].y + bars[1].h / 2, 0);
  });
});

describe("a combo's line through a short bridge bar", () => {
  it("leaves every number of the shipped bridge combo clear", () => {
    const shown: ChartConfig[] = [];
    const walk = (o: unknown): void => {
      if (!o || typeof o !== "object") return;
      const c = o as ChartConfig;
      if (c.kind === "combo" && c.combo?.columns === "waterfall") shown.push(c);
      else Object.values(o).forEach(walk);
    };
    walk(JSON.parse(readFileSync("examples/showcase.json", "utf8")));
    expect(shown.length).toBeGreaterThan(0);
    for (const cfg of shown) {
      const nodes = nodesOf({ ...cfg, width: 480, height: 300 });
      const lines = linesOf(nodes, /^combo-line-/);
      const hit = texts(nodes, /^(combo-)?label-/).filter((t) => {
        const b = tightBox(t);
        return lines.some((l) => lineMeetsBox(l, { x: b.x + 1, y: b.y + b.h * 0.15, w: b.w - 2, h: b.h * 0.7 }));
      });
      expect(hit.map((t) => t.text)).toEqual([]);
    }
  });
});

describe("a sideways line's name that goes further along its row", () => {
  it("never stands nearer to another line than to its own", () => {
    const nodes = nodesOf({
      kind: "combo",
      horizontal: true,
      width: 960,
      height: 540,
      title: "Bridge",
      combo: { columns: "waterfall" },
      waterfall: { totalIndices: [7] },
      data: {
        categories: ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug"],
        series: [
          { name: "Delta", values: [100, 20, -15, 12, -8, 18, -6, 121] },
          { name: "Operating margin after restructuring %", type: "line", values: [24, 23, 14, 15, 11, 17, 24, 14] },
          { name: "Capital expenditure ratio, trailing", type: "line", values: [21, 15, 20, 10, 18, 11, 3, 2] },
          { name: "Customer satisfaction index", type: "line", values: [10, 10, 2, 2, 2, 7, 11, 21] },
        ],
      },
      decorations: { seriesLabels: true, segmentLabels: true },
      style: { fontSize: 10 },
    });
    const name = nodes.find((n): n is TextNode => n.kind === "text" && n.text.startsWith("Capital"))!;
    const own = nodes.find((n): n is RectNode => n.name === "combo-marker-2-6")!;
    // Beside its own point in July, which is at the left, and not past the other lines' points there.
    expect(tightBox(name).x - (own.x + own.w)).toBeLessThan(40);
  });
});

describe("a combo line's number in a small chart", () => {
  const showcase: ChartConfig[] = [];
  const walk = (o: unknown): void => {
    if (!o || typeof o !== "object") return;
    const c = o as ChartConfig;
    if (c.kind && c.data) showcase.push(c);
    else Object.values(o).forEach(walk);
  };
  walk(JSON.parse(readFileSync("examples/showcase.json", "utf8")));
  const combos = showcase.filter((c) => c.kind === "combo" && !c.horizontal);

  it.each([12, 14, 16])("stands clear of its own marker at %d pt", (fontSize) => {
    expect(combos.length).toBeGreaterThan(4);
    const on: string[] = [];
    for (const cfg of combos) {
      const nodes = nodesOf({ ...cfg, width: 320, height: 220, style: { ...cfg.style, fontSize } });
      for (const t of texts(nodes, /^combo-label-/)) {
        const mark = nodes.find(
          (n): n is RectNode => n.kind === "rect" && n.name === t.name!.replace("label", "marker"),
        );
        const b = tightBox(t);
        // The digits, not the line box round them.
        const digits = { ...b, y: b.y + b.h * 0.2, h: b.h * 0.6 };
        if (mark && overlaps(digits, mark)) on.push(`${cfg.title}: ${t.text}`);
      }
    }
    expect(on).toEqual([]);
  });
});
