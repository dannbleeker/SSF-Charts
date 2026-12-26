import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { LineNode, SceneNode, TextNode } from "../src/core/scene";
import { overlaps, tightBox } from "../src/core/collide";
import type { ChartConfig } from "../src/core/types";

const text = (nodes: SceneNode[], name: string) =>
  nodes.find((n): n is TextNode => n.kind === "text" && n.name === name)!;
const line = (nodes: SceneNode[], name: string) =>
  nodes.find((n): n is LineNode => n.kind === "line" && n.name === name)!;

describe("numbers that stand by their own mark", () => {
  it.each([
    [500, 480],
    [480, 500],
  ])(
    "two value lines close together (%i and %i) each have their number beside them, and none on the other's",
    (a, b) => {
      const { nodes } = buildChart({
        kind: "clustered",
        data: {
          categories: ["North", "South", "East", "West", "Central", "Online"],
          series: [
            { name: "2024", values: [420, 380, 510, 290, 350, 610] },
            { name: "2025", values: [460, 400, 540, 330, 360, 700] },
          ],
        },
        decorations: { valueLines: [a, b].map((value) => ({ mode: "value" as const, value })) },
        width: 640,
        height: 360,
      } as ChartConfig);
      for (const [own, other] of [
        [0, 1],
        [1, 0],
      ]) {
        const box = tightBox(text(nodes, `value-line-label-${own}`));
        const y = line(nodes, `value-line-${own}`).y1;
        const its = line(nodes, `value-line-${other}`).y1;
        expect(Math.min(Math.abs(box.y - y), Math.abs(box.y + box.h - y)), "far from its own line").toBeLessThan(5);
        expect(its > box.y && its < box.y + box.h, "the other line runs through it").toBe(false);
      }
    },
  );

  it.each(
    (["clustered", "stacked", "line", "combo"] as const).flatMap((kind) =>
      [
        [500, 480, 460],
        [500, 480, 460, 440],
        [440, 500, 460, 480],
        [500, 495, 490],
      ].map((at) => [kind, at] as const),
    ),
  )("of several value lines close together no number reads as another's (%s, %j)", (kind, at) => {
    const { nodes } = buildChart({
      kind,
      data: {
        categories: ["North", "South", "East", "West"],
        series: [
          { name: "2023", values: [300, 380, 610, 450] },
          { name: "2024", values: [320, 400, 560, 430] },
        ],
      },
      decorations: { valueLines: at.map((value) => ({ mode: "value" as const, value })) },
      width: 480,
      height: 300,
    } as ChartConfig);
    const index = (name: string) => nodes.findIndex((n) => n.name === name);
    const height = (i: number) => line(nodes, `value-line-${i}`).y1;
    const boxes = at.map((_, i) => tightBox(text(nodes, `value-line-label-${i}`)));
    at.forEach((value, i) => {
      const middle = (b: { y: number; h: number }) => b.y + b.h / 2;
      const nearest = at
        .map((_, k) => k)
        .sort((p, q) => Math.abs(height(p) - middle(boxes[i])) - Math.abs(height(q) - middle(boxes[i])))[0];
      expect(at[nearest], `the line nearest to ${value}`).toBe(value);
      boxes.slice(0, i).forEach((b) => expect(overlaps(b, boxes[i]), `${value} on another number`).toBe(false));
      // On its own line it stands on a plate, over every line; over or under it, no line strikes it.
      const onLine = value !== Math.max(...at) && value !== Math.min(...at);
      expect(index(`value-line-plate-${i}`) > index("value-line-2"), `a plate under ${value}`).toBe(onLine);
      if (onLine) expect(index(`value-line-label-${i}`)).toBe(index(`value-line-plate-${i}`) + 1);
    });
  });

  it.each([
    [480, 360, 16],
    [400, 300, 11],
  ])(
    "a sideways combo keeps a gap between a line's number and the total (%i x %i, %i pt)",
    (width, height, fontSize) => {
      const { nodes } = buildChart({
        kind: "combo",
        horizontal: true,
        secondaryAxis: true,
        data: {
          categories: ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug"],
          series: [
            { name: "Online", values: [120, 135, 150, 170, 160, 185, 210, 230] },
            { name: "Stores", values: [200, 190, 185, 180, 175, 170, 160, 150] },
            { name: "Margin%", type: "line", values: [28, 30, 29, 33, 31, 35, 36, 38] },
          ],
        },
        decorations: { totals: true, segmentLabels: true },
        style: { fontSize },
        width,
        height,
      } as ChartConfig);
      const of = (re: RegExp) =>
        nodes
          .filter((n): n is TextNode => n.kind === "text" && re.test(n.name ?? ""))
          .map((n) => ({ n, b: tightBox(n) }));
      const numbers = of(/^combo-label-/);
      expect(numbers.length).toBeGreaterThan(0);
      for (const t of of(/^total-/))
        for (const c of numbers) {
          const apart = Math.max(t.b.x - (c.b.x + c.b.w), c.b.x - (t.b.x + t.b.w));
          const sameRow = t.b.y < c.b.y + c.b.h && c.b.y < t.b.y + t.b.h;
          if (sameRow) expect(apart, `${c.n.text} and ${t.n.text}`).toBeGreaterThan(1.99);
        }
    },
  );

  it("weeks W1 to W52 are thinned out before their wide letters touch", () => {
    const weeks = (letter: string) =>
      buildChart({
        kind: "line",
        data: {
          categories: Array.from({ length: 52 }, (_, i) => `${letter}${i + 1}`),
          series: [{ name: "S", values: Array.from({ length: 52 }, (_, i) => 100 + i) }],
        },
        width: 960,
        height: 540,
      } as ChartConfig).nodes.filter((n) => n.kind === "text" && /^category-/.test(n.name ?? "") && n.text).length;
    expect(weeks("W")).toBeLessThan(30);
    expect(weeks("W")).toBeGreaterThan(8);
  });

  it.each(["stacked", "clustered"] as const)(
    "the grand total stands over the last column's own total, not under it (%s)",
    (kind) => {
      const { nodes } = buildChart({
        kind,
        title: "Revenue by region, EUR m",
        data: {
          categories: ["2020", "2021", "2022", "2023", "2024"],
          series: [
            { name: "Europe", values: [300, 340, 380, 420, 470] },
            { name: "Asia", values: [220, 240, 250, 290, 310] },
            { name: "Americas", values: [120, 140, 150, 170, 190] },
          ],
        },
        decorations: { valueAxis: true, grandTotal: true, totals: true, cagr: { from: 0, to: 4 }, seriesLabels: true },
        style: { fontSize: 16 },
        width: 480,
        height: 300,
      } as ChartConfig);
      const grand = tightBox(text(nodes, "grand-total"));
      const own = tightBox(text(nodes, "total-4"));
      expect(text(nodes, "total-4").text).toBe("970");
      expect(grand.y + grand.h).toBeLessThanOrEqual(own.y);
    },
  );

  it.each([2100, 2150])("the first column's total steps over a line at %i, whose own number makes room", (value) => {
    const { nodes } = buildChart({
      kind: "stacked",
      title: "Net sales 2026, DKK m",
      data: {
        categories: ["Nordics", "DACH", "UK & Ireland", "Benelux"],
        series: [
          { name: "Online", values: [1210, 1460, 1330, 1840] },
          { name: "Stores", values: [820, 950, 870, 760] },
        ],
      },
      decorations: { totals: true, valueLines: [{ mode: "value", value }] },
      width: 420,
      height: 300,
    } as ChartConfig);
    const total = tightBox(text(nodes, "total-0"));
    const number = tightBox(text(nodes, "value-line-label-0"));
    const y = line(nodes, "value-line-0").y1;
    expect(y).toBeGreaterThanOrEqual(total.y + total.h);
    expect(Math.max(number.x - total.x - total.w, total.x - number.x - number.w)).toBeGreaterThan(5);
    for (const n of nodes)
      if (n.kind === "rect" && /^seg-/.test(n.name ?? "")) expect(overlaps(n, number), n.name).toBe(false);
  });

  const uptime = (values: number[], lines: number[], more = {}) =>
    buildChart({
      kind: "clustered",
      width: 480,
      height: 300,
      data: { categories: ["Q1", "Q2", "Q3", "Q4"], series: [{ name: "Uptime", values }] },
      decorations: { valueAxis: true, valueLines: lines.map((value) => ({ mode: "value", value })) },
      ...more,
    } as ChartConfig).nodes;

  it("a value line's number is the number that was typed, not rounded to the columns' precision", () => {
    const typed = (v: number, more = {}) => text(uptime([91, 96, 93, 95], [v], more), "value-line-label-0").text;
    expect(typed(99.5)).toBe("99.5");
    expect(typed(92.25)).toBe("92.25");
    expect(typed(92)).toBe("92");
    expect(typed(99.5, { numberFormat: { decimals: 0 } })).toBe("100");
  });

  it.each([
    [600, 595],
    [600, 597],
  ])("two lines at the top of the chart (%i and %i) each show their number", (...pair) => {
    const nodes = uptime([268, 490, 589, 503], pair);
    const [a, b] = [0, 1].map((i) => tightBox(text(nodes, `value-line-label-${i}`)));
    expect(overlaps(a, b)).toBe(false);
    const order = (name: string) => nodes.findIndex((n) => n.name === name);
    for (const [plate, label] of [
      ["value-line-plate-0", "value-line-label-1"],
      ["value-line-plate-1", "value-line-label-0"],
    ]) {
      const p = nodes[order(plate)];
      if (p?.kind === "rect" && order(plate) > order(label))
        expect(overlaps(p, label.endsWith("0") ? a : b)).toBe(false);
    }
  });

  it("the last column's total steps over a value line where the grand total stood", () => {
    const { nodes } = buildChart({
      kind: "stacked",
      title: "Revenue",
      width: 480,
      height: 300,
      data: {
        categories: ["2020", "2021", "2022", "2023", "2024"],
        series: [
          { name: "Europe", values: [300, 340, 380, 420, 470] },
          { name: "Asia", values: [220, 240, 250, 290, 310] },
          { name: "Americas", values: [120, 140, 150, 170, 190] },
        ],
      },
      decorations: { valueAxis: true, totals: true, grandTotal: true, valueLines: [{ mode: "value", value: 1000 }] },
    } as ChartConfig);
    const total = tightBox(text(nodes, "total-4"));
    expect(total.y + total.h).toBeLessThanOrEqual(line(nodes, "value-line-0").y1);
    expect(overlaps(total, tightBox(text(nodes, "grand-total")))).toBe(false);
  });
});
