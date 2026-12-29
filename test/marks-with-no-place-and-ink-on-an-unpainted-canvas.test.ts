import { describe, expect, it } from "vitest";
import { buildAgendaScene } from "../src/core/agenda";
import { buildChart } from "../src/core/chart";
import { contrastRatio } from "../src/core/color";
import { sampleConfig } from "../src/core/samples";
import type { LineNode, RectNode, SceneNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import { inkOf, sharedInk } from "./helpers/label-ink";

const texts = (nodes: readonly SceneNode[], name: RegExp) =>
  nodes.filter((n): n is TextNode => n.kind === "text" && name.test(n.name ?? "") && !!n.text);
const line = (nodes: readonly SceneNode[], name: string) =>
  nodes.find((n): n is LineNode => n.kind === "line" && n.name === name);

describe("a bar's number that leaves the bar for a target tick", () => {
  const cfg: ChartConfig = {
    kind: "clustered",
    width: 220,
    height: 200,
    data: {
      categories: ["2020", "2021", "2022", "2023"],
      series: [
        { name: "Actual", values: [200, 37, 35, -33] },
        { name: "Target", values: [32, 20, 19, 13] },
      ],
    },
    decorations: { segmentLabels: true, totals: true },
  };
  it.each([false, true])("stays on its bar's side of zero (sideways: %s)", (horizontal) => {
    const { nodes } = buildChart({ ...cfg, horizontal });
    const base = line(nodes, "baseline")!;
    for (const label of texts(nodes, /^label-0-[12]$/)) {
      const ink = inkOf(label);
      if (horizontal) expect(ink.x0, label.text).toBeGreaterThanOrEqual(base.x1);
      else expect(ink.y1, label.text).toBeLessThanOrEqual(base.y1);
    }
  });
});

describe("the labels of a sideways range", () => {
  const range = (values: number[][], labelContent?: ("series" | "value")[]): ChartConfig => ({
    kind: "clustered",
    horizontal: true,
    width: 480,
    height: 300,
    data: {
      categories: ["Sales", "Ops"],
      series: values.map((v, i) => ({ name: ["Alpha", "Bravo", "Core"][i], values: v })),
    },
    decorations: { barStyle: "range", segmentLabels: true, ...(labelContent ? { labelContent } : {}) },
  });
  it.each([
    [
      "equal ends",
      range(
        [
          [48, 30],
          [48, 70],
        ],
        ["series", "value"],
      ),
      4,
    ],
    [
      "ends close together",
      range([
        [40, 50],
        [42, 80],
      ]),
      4,
    ],
    [
      "a third dot",
      range([
        [40, 0],
        [42, 30],
        [41, 31],
      ]),
      5,
    ],
  ] as const)("stand clear of one another with %s", (_, cfg, n) => {
    const labels = texts(buildChart(cfg).nodes, /^label-/);
    expect(labels.length).toBeGreaterThanOrEqual(n);
    for (const a of labels)
      for (const b of labels) if (a !== b) expect(sharedInk(a, b), `${a.text} over ${b.text}`).toBeLessThan(0.5);
  });
});

describe("a log axis has no place for zero or less", () => {
  const cfg = (kind: "clustered" | "line"): ChartConfig => ({
    kind,
    width: 320,
    height: 200,
    logScale: true,
    data: {
      categories: ["a", "b", "c"],
      series: [
        { name: "S", values: [5, -30, 10] },
        { name: "Error", values: [1, 2, 1] },
      ],
    },
    decorations: {
      valueLines: [{ mode: "mean" }],
      difference: { from: 0, to: 2, fromValueLine: 0, percent: false },
    },
  });
  it.each(["clustered", "line"] as const)("for a mean, an arrow from it or a whisker (%s)", (kind) => {
    const { nodes } = buildChart(cfg(kind));
    expect(nodes.filter((n) => n.name?.startsWith("value-line"))).toEqual([]);
    expect(texts(nodes, /^diff-label$/).map((t) => t.text)).toEqual(["+5"]);
    expect(nodes.some((n) => n.name === "error-0")).toBe(true);
    expect(nodes.some((n) => /^error-(\w+-)?1$/.test(n.name ?? ""))).toBe(false);
  });
});

describe("light ink with no background painted", () => {
  const style = { background: "transparent", text: "#ffffff", mutedText: "#c9c9c9" };
  it("is laid out for the dark slide it is meant for", () => {
    const agenda = buildAgendaScene(["One", "Two"], { highlight: 1, style });
    const bar = agenda.nodes.find((n): n is RectNode => n.kind === "rect" && n.name === "agenda-hl-1")!;
    expect(contrastRatio("#ffffff", bar.fill!)).toBeGreaterThan(7);
    const box = buildChart({ ...sampleConfig("boxplot"), width: 480, height: 300, style });
    const boxes = box.nodes.filter((n): n is RectNode => n.kind === "rect" && /^box-/.test(n.name ?? ""));
    expect(boxes.length).toBeGreaterThan(0);
    for (const b of boxes) expect(contrastRatio("#ffffff", b.fill!)).toBeGreaterThan(4.5);
  });
  it("and dark ink still for a white one", () => {
    const pale = (background: string) =>
      buildAgendaScene(["One", "Two"], { highlight: 1, style: { background } }).nodes;
    expect(JSON.stringify(pale("transparent"))).toContain("#eaf2fc");
  });
});

it("a narrow sunburst gives the room of the names it cannot hold to the ring", () => {
  const ring = (width: number, height: number) => {
    const { nodes } = buildChart({ ...sampleConfig("sunburst"), width, height });
    return Math.max(...nodes.map((n) => (n.kind === "wedge" ? n.r : 0)));
  };
  for (const [w, h] of [
    [80, 270],
    [100, 270],
    [120, 270],
    [120, 90],
  ])
    expect(ring(w, h), `${w}x${h}`).toBeGreaterThan(20);
});
