import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { tightBox, type Box } from "../src/core/collide";
import type { EllipseNode, RectNode, SceneNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/**
 * A bubble on a quadrant's top corner covered the name standing there ("Question marks" under Lambda). The name now takes the
 * first corner of its own zone that no mark covers: the corner it has, the zone's other top corner, then its bottom corners.
 */
const names = ["Alpha", "Beta platform", "Gamma", "Delta analytics", "Epsilon", "Zeta cloud", "Eta"];
const labels = ["Stars", "Question marks", "Dogs", "Cash cows"];
const quadrants = { x: 50, y: 50, labels };

const bubbles = (): ChartConfig =>
  ({
    kind: "bubble",
    width: 640,
    height: 360,
    title: "Portfolio",
    data: {
      categories: [...names, "Theta services", "Iota", "Kappa retail", "Lambda", "Mu"],
      series: [
        { name: "X", values: [10, 25, 40, 48, 50, 52, 55, 62, 70, 78, 85, 45] },
        { name: "Y", values: [20, 55, 70, 48, 52, 50, 45, 80, 30, 60, 90, 52] },
        { name: "Size", values: [10, 40, 90, 25, 55, 70, 15, 35, 60, 20, 45, 30] },
      ],
    },
    decorations: { quadrants },
  }) as ChartConfig;

const marksOf = (nodes: SceneNode[]) =>
  nodes.filter((n): n is EllipseNode => n.kind === "ellipse" && /^point-\d+$/.test(n.name ?? ""));
/** Whether any of the box lies under the circle. */
const covers = (b: Box, m: EllipseNode) =>
  Math.hypot(m.cx - Math.min(Math.max(m.cx, b.x), b.x + b.w), m.cy - Math.min(Math.max(m.cy, b.y), b.y + b.h)) < m.rx;
const nameNodes = (nodes: SceneNode[]) =>
  nodes.filter((n): n is TextNode => n.kind === "text" && /^quadrant-label-\d$/.test(n.name ?? ""));
const zoneOf = (nodes: SceneNode[], name: TextNode) =>
  nodes.find((n): n is RectNode => n.kind === "rect" && n.name === `quadrant-${name.name!.slice(-1)}`)!;

describe("a quadrant's name stands in a corner no mark covers", () => {
  it("a bubble on the corner it had does not cover it", () => {
    const { nodes } = buildChart(bubbles());
    const marks = marksOf(nodes);
    expect(marks.length).toBe(12);
    for (const name of nameNodes(nodes)) {
      const ink = tightBox(name);
      const zone = zoneOf(nodes, name);
      expect(
        marks.some((m) => covers(ink, m)),
        name.text,
      ).toBe(false);
      expect(ink.x >= zone.x && ink.x + ink.w <= zone.x + zone.w, `${name.text} inside its zone, across`).toBe(true);
      expect(ink.y >= zone.y && ink.y + ink.h <= zone.y + zone.h, `${name.text} inside its zone, down`).toBe(true);
    }
  });

  it("a name no mark covers stays in the top corner it has", () => {
    const cfg = bubbles();
    cfg.kind = "scatter";
    cfg.data.series.pop();
    const { nodes } = buildChart(cfg);
    const at = nameNodes(nodes).map((n) => [n.align, n.valign]);
    expect(at).toEqual([
      ["left", "top"],
      ["right", "top"],
      ["left", "top"],
      ["right", "top"],
    ]);
  });

  it("a round bubble whose square corner reaches the name does not move it", () => {
    const items = JSON.parse(readFileSync("examples/showcase.json", "utf8")) as ChartConfig[];
    const at = buildChart(items.find((c) => c.title === "Bubble size legend + quadrant matrix")!).nodes;
    expect(nameNodes(at).find((n) => n.text === "Cash cows")!.valign).toBe("top");
  });

  it("with every corner covered the name stays where it was", () => {
    const xs: number[] = [];
    const ys: number[] = [];
    const cats: string[] = [];
    for (let i = 0; i <= 10; i++)
      for (let j = 0; j <= 10; j++) {
        xs.push(i * 10);
        ys.push(j * 10);
        cats.push(`p${i}-${j}`);
      }
    const cfg = {
      kind: "bubble",
      width: 640,
      height: 360,
      data: {
        categories: cats,
        series: [
          { name: "X", values: xs },
          { name: "Y", values: ys },
          { name: "Size", values: xs.map(() => 100) },
        ],
      },
      decorations: { quadrants, segmentLabels: false },
    } as ChartConfig;
    const { nodes } = buildChart(cfg);
    for (const name of nameNodes(nodes)) {
      expect([name.valign, name.y], name.text).toEqual(["top", zoneOf(nodes, name).y + 2]);
      expect(name.align, name.text).toBe(name.name!.endsWith("1") || name.name!.endsWith("3") ? "right" : "left");
    }
  });
});

describe("a point's name and a quadrant's", () => {
  it("never print over each other, however many points there are", () => {
    let seed = 5;
    const next = () => (seed = (seed * 16807) % 2147483647) / 2147483647;
    const values = (n: number) => Array.from({ length: n }, () => Math.round(next() * 100));
    for (let i = 0; i < 120; i++) {
      const n = 6 + (i % 14);
      const [width, height] = [
        [320, 200],
        [480, 300],
        [640, 360],
      ][i % 3];
      const { nodes } = buildChart({
        kind: i % 2 ? "bubble" : "scatter",
        width,
        height,
        data: {
          categories: values(n).map((_, c) => `Point ${c + 1}`),
          series: ["X", "Y", ...(i % 2 ? ["Size"] : [])].map((name) => ({ name, values: values(n) })),
        },
        decorations: { segmentLabels: true, quadrants },
      } as ChartConfig);
      const texts = nodes.filter((t): t is TextNode => t.kind === "text" && !!t.text);
      const points = texts.filter((t) => /^label-/.test(t.name ?? "")).map(tightBox);
      expect(points.length).toBeGreaterThan(0);
      for (const q of nameNodes(nodes).map(tightBox))
        expect(
          points.filter((p) => p.x < q.x + q.w && p.x + p.w > q.x && p.y < q.y + q.h && p.y + p.h > q.y),
          `chart ${i}`,
        ).toEqual([]);
    }
  });

  it("leave the largest bubble its name: the quadrant's goes to another corner", () => {
    const { nodes } = buildChart({
      kind: "bubble",
      width: 640,
      height: 360,
      title: "Products: price vs rating",
      data: {
        categories: [
          "Alpha",
          "Beta",
          "Gamma",
          "Delta",
          "Epsilon Lite",
          "Zeta",
          "Eta",
          "Theta",
          "Iota",
          "Kappa",
          "Lambda",
          "Mu",
        ],
        series: [
          { name: "X", values: [99, 149, 299, 59, 39, 199, 129, 249, 79, 179, 89, 219] },
          { name: "Y", values: [4.2, 4.5, 4.8, 3.6, 3.9, 4.4, 4.1, 4.7, 3.8, 4.3, 4.0, 4.6] },
          { name: "Group", values: [1, 1, 2, 3, 3, 2, 1, 2, 3, 1, 3, 2] },
          { name: "Size", values: [1200, 800, 300, 2500, 3100, 450, 900, 220, 1800, 600, 1400, 350] },
        ],
      },
      decorations: {
        segmentLabels: true,
        quadrants: { x: 150, y: 4.2, labels: ["Premium", "Stars", "Budget", "Question marks"] },
      },
    } as ChartConfig);
    expect(nodes.find((n) => n.name === "label-4")).toMatchObject({ text: "Epsilon Lite" });
    expect(nameNodes(nodes).find((n) => n.text === "Budget")!.valign).toBe("bottom");
  });
});
