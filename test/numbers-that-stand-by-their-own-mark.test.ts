import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { LineNode, SceneNode, TextNode } from "../src/core/scene";
import { tightBox } from "../src/core/collide";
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

  it("the middle one of three value lines close together has a plate under its number, so no line strikes it", () => {
    const { nodes } = buildChart({
      kind: "clustered",
      data: { categories: ["North", "South", "East"], series: [{ name: "2024", values: [300, 380, 610] }] },
      decorations: { valueLines: [500, 480, 460].map((value) => ({ mode: "value" as const, value })) },
      width: 640,
      height: 360,
    } as ChartConfig);
    const at = (name: string) => nodes.findIndex((n) => n.name === name);
    const box = tightBox(text(nodes, "value-line-label-1"));
    const y = line(nodes, "value-line-0").y1;
    expect(y > box.y && y < box.y + box.h, "the upper line passes there").toBe(true);
    expect(at("value-line-plate-1")).toBeGreaterThan(at("value-line-0"));
    expect(at("value-line-label-1")).toBeGreaterThan(at("value-line-plate-1"));
    expect(at("value-line-plate-0")).toBe(-1);
    expect(at("value-line-plate-2")).toBe(-1);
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
});
