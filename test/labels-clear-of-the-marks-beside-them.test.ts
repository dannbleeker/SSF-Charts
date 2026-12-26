import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { tightBox } from "../src/core/collide";
import { contrastRatio } from "../src/core/color";
import { lineMeetsBox } from "../src/core/layout/line-labels";
import type { LineNode, RectNode, SceneNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

const nodesOf = (cfg: unknown): SceneNode[] => buildChart(cfg as ChartConfig).nodes;
const text = (nodes: SceneNode[], name: string) => nodes.find((n) => n.name === name) as TextNode;
const lines = (nodes: SceneNode[], re: RegExp) =>
  nodes.filter((n): n is LineNode => n.kind === "line" && re.test(n.name ?? ""));

describe("the rule over a waterfall's detail group", () => {
  const bridge = (horizontal: boolean) => ({
    kind: "waterfall",
    title: "Revenue bridge",
    width: 640,
    height: 360,
    horizontal,
    data: {
      categories: ["FY24", "Growth", "Nordics", "DACH", "Benelux", "UK", "Price", "FY25"],
      series: [{ name: "x", values: [500, 90, 10, 30, 20, 30, 22, 0] }],
    },
    waterfall: { totalIndices: [0, 7], detailGroups: [{ of: 1, indices: [2, 3, 4, 5] }] },
    decorations: { segmentLabels: true, connectors: true },
  });

  it.each([false, true])("runs through no number (sideways: %s)", (horizontal) => {
    const nodes = nodesOf(bridge(horizontal));
    const rule = lines(nodes, /^connector-1$/)[0];
    expect(rule).toBeDefined();
    // The numbers that stand beside their bar; one inside a bar has the bar behind it.
    const beside = [2, 3, 4, 5]
      .map((c) => text(nodes, `label-${c}`))
      .filter((t) => t.color === text(nodes, "title").color);
    expect(beside.length).toBeGreaterThan(1);
    for (const t of beside) {
      const ink = tightBox(t);
      const [at, from, to] = horizontal ? [rule.x1, ink.x, ink.x + ink.w] : [rule.y1, ink.y, ink.y + ink.h];
      expect(at > from && at < to, t.text).toBe(false);
    }
  });
});

describe("the ring numbers of radial bars", () => {
  const rose = (values: number[]) => ({
    kind: "radar",
    title: "Share",
    width: 640,
    height: 360,
    data: { categories: values.map((_, i) => `C${i}`), series: [{ name: "FY25", values }] },
    radar: { bars: true },
  });
  const ticks = (nodes: SceneNode[]) =>
    nodes.filter((n): n is TextNode => n.kind === "text" && /^tick-\d/.test(n.name ?? ""));
  const lastBar = (nodes: SceneNode[]) => nodes.map((n) => n.kind).lastIndexOf("wedge");

  it("stand on the side the first bar does not cover, over the bars", () => {
    const nodes = nodesOf(rose([420, 310, 280, 150]));
    expect(ticks(nodes).length).toBe(3);
    for (const t of ticks(nodes)) expect(nodes.indexOf(t)).toBeGreaterThan(lastBar(nodes));
    expect(text(nodes, "tick-400").align).toBe("right");
    expect(text(nodes, "tick-600").align).toBe("left");
    expect(nodes.some((n) => /^tick-plate/.test(n.name ?? ""))).toBe(false);
  });

  it("get a plate where a bar stands on both sides", () => {
    const nodes = nodesOf(rose([420, 310, 280, 420]));
    const plate = nodes.findIndex((n) => n.name === "tick-plate-200");
    expect(plate).toBeGreaterThan(lastBar(nodes));
    expect(nodes.findIndex((n) => n.name === "tick-200")).toBeGreaterThan(plate);
  });
});

describe("the date on a gantt bar", () => {
  const day = (s: string) => Math.floor(Date.parse(s) / 86400000);
  const plan = (dark: boolean) => ({
    kind: "gantt",
    width: 640,
    height: 360,
    ...(dark ? { style: { background: "#1c1c1c", text: "#f2f2f2" } } : {}),
    data: {
      dates: true,
      categories: ["Design", "Build"],
      series: [
        { name: "Start", values: [day("2026-11-23"), day("2026-12-14")] },
        { name: "End", values: [day("2026-12-11"), day("2027-01-15")] },
        { name: "% Complete", values: [100, 0] },
      ],
    },
    decorations: { segmentLabels: true },
  });

  it.each([false, true])("reads on the done part it stands on (dark: %s)", (dark) => {
    const nodes = nodesOf(plan(dark));
    const done = nodes.find((n) => n.name === "progress-0") as RectNode;
    expect(contrastRatio(text(nodes, "bar-label-0").color, done.fill)).toBeGreaterThan(4);
    const bar = nodes.find((n) => n.name === "bar-1") as RectNode;
    expect(contrastRatio(text(nodes, "bar-label-1").color, bar.fill)).toBeGreaterThan(4);
  });
});

describe("a funnel label with the stage's name in it", () => {
  it("gives up the name before the number", () => {
    const nodes = nodesOf({
      kind: "funnel",
      title: "Pipeline",
      width: 320,
      height: 200,
      data: {
        categories: ["Leads", "Marketing qualified leads", "Sales qualified leads", "Proposal sent", "Won"],
        series: [{ name: "Deals", values: [12400, 6200, 2900, 1100, 420] }],
      },
      decorations: { segmentLabels: true, labelContent: ["category", "value", "percent"] },
    });
    const said = nodes
      .filter((n): n is TextNode => n.kind === "text" && /^stage-value-/.test(n.name ?? ""))
      .map((n) => n.text);
    expect(said.length).toBe(5);
    for (const t of said) expect(t).toMatch(/\d%$/);
    expect(said.join("")).not.toContain("…");
  });
});

describe("the dashed lines to a pie's breakout bar", () => {
  it.each([
    [320, 200],
    [400, 240],
    [640, 360],
  ])("run through no slice's label at %ix%i", (width, height) => {
    const nodes = nodesOf({
      kind: "pie",
      title: "Revenue by region",
      width,
      height,
      data: {
        categories: ["Nordics", "DACH", "UK & Ireland", "Benelux", "France", "Southern Europe", "Rest of world"],
        series: [{ name: "Revenue", values: [34.2, 22.5, 14.8, 9.1, 7.3, 5.4, 3.2] }],
      },
      pie: { breakout: [4, 5, 6] },
      decorations: { segmentLabels: true },
    });
    const conns = lines(nodes, /^breakout-conn-/);
    expect(conns.length).toBe(2);
    const labels = nodes.filter((n): n is TextNode => n.kind === "text" && /^label-\d/.test(n.name ?? ""));
    expect(labels.length).toBe(4);
    for (const t of labels) for (const l of conns) expect(lineMeetsBox(l, tightBox(t)), t.text).toBe(false);
  });
});
