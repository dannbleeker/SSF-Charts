import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { overlaps, tightBox } from "../src/core/collide";
import type { SceneNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

const chart = (
  series: [string, number[], "line"?][],
  size: [number, number, number],
  extra: Partial<ChartConfig> = {},
): ChartConfig => ({
  kind: "combo",
  width: size[0],
  height: size[1],
  style: { fontSize: size[2] },
  data: {
    categories: series[0][1].map((_, i) => `Q${i + 1}`),
    series: series.map(([name, values, type]) => ({ name, values, ...(type ? { type } : {}) })),
  },
  decorations: { segmentLabels: true },
  ...extra,
});

const text = (nodes: SceneNode[], name: string) =>
  nodes.find((n): n is TextNode => n.kind === "text" && n.name === name)?.text;

describe("keeping a number off the zero line costs no other number", () => {
  it.each<[string, ChartConfig, string, string]>([
    [
      "a sideways line chart",
      chart(
        [
          ["L0", [137, -45]],
          ["L1", [8, -24]],
          ["L2", [-4, -10]],
        ],
        [480, 405, 12],
        { kind: "line", horizontal: true },
      ),
      "label-0-1",
      "-45",
    ],
    [
      "an upright combo",
      chart(
        [
          ["Sales", [-290, -269]],
          ["Cost", [-444, 570]],
          ["L0", [-108, -207], "line"],
          ["L1", [1426, 76], "line"],
        ],
        [720, 300, 10],
      ),
      "combo-label-1-1",
      "76",
    ],
    [
      "a sideways combo",
      chart(
        [
          ["Sales", [905, 1097]],
          ["Cost", [963, 246]],
          ["L0", [817, 1563], "line"],
          ["L1", [-399, 1071], "line"],
          ["L2", [-133, 842], "line"],
        ],
        [480, 300, 14],
        { horizontal: true },
      ),
      "combo-label-1-0",
      "-399",
    ],
    [
      "numbers put in the order of their lines",
      chart(
        [
          ["S0", [-21, 48, -55]],
          ["S1", [-42, 34, 39], "line"],
          ["S2", [-1, -15, 87], "line"],
          ["S3", [24, -33, 14], "line"],
        ],
        [360, 260, 14],
      ),
      "combo-label-1-0",
      "-1",
    ],
  ])("draws every number of %s", (_, cfg, name, shown) => {
    expect(text(buildChart(cfg).nodes, name)).toBe(shown);
  });

  it("does not print a sideways number on its own point's marker", () => {
    const cfg = chart(
      [
        ["S0", [87, 76, 10, 92, 71, 21]],
        ["S1", [41, 30, 3, 64, 42, 7]],
      ],
      [240, 180, 14],
      { kind: "line", horizontal: true },
    );
    const nodes = buildChart(cfg).nodes;
    const label = nodes.find((n): n is TextNode => n.kind === "text" && n.name === "label-1-2");
    const mark = nodes.find((n) => n.name === "marker-1-2");
    if (mark?.kind !== "rect") throw new Error("no marker");
    // Left out, or clear of it.
    if (label) expect(label.align === "left" && label.x >= mark.x + mark.w).toBe(true);
  });
});

describe("a callout", () => {
  it.each(["mekko", "stacked", "clustered", "combo"] as const)("moves no number of a %s chart to the title", (kind) => {
    const plain = { ...sampleConfig(kind), width: 480, height: 300 };
    const numbers = (cfg: ChartConfig) =>
      buildChart(cfg).nodes.flatMap((n) =>
        n.kind === "text" && /^(?:total-|combo-label-)/.test(n.name ?? "") ? [[n.name, n.x, n.y]] : [],
      );
    for (const category of [0, 1, 2]) {
      const marked = {
        ...plain,
        decorations: { ...plain.decorations, callouts: [{ text: "Price change", category }] },
      };
      expect(numbers(marked)).toEqual(numbers(plain));
    }
  });
});

describe("a series name keeps off a callout", () => {
  it("steps clear of the bubble's sentence", () => {
    const nodes = buildChart({
      kind: "stacked100",
      width: 240,
      height: 180,
      title: "Channel mix",
      data: {
        categories: ["2025", "2026", "2027", "2028"],
        series: [
          { name: "Research and development", values: [47, 61, 7, -51] },
          { name: "APAC", values: [38, -18, -27, 7] },
          { name: "Other", values: [72, 1, 33, 19] },
          { name: "EMEA", values: [-31, -4, 27, -41] },
        ],
      },
      style: { fontSize: 18 },
      decorations: { stepped: "after", callouts: [{ text: "New contract signed", category: 1 }] },
    }).nodes;
    const texts = nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text);
    const sentence = texts.filter((t) => /^callout-text-/.test(t.name ?? "")).map(tightBox);
    const names = texts.filter((t) => /^series-label-/.test(t.name ?? "")).map(tightBox);
    expect(sentence.length).toBeGreaterThan(0);
    expect(names.filter((a) => sentence.some((b) => overlaps(a, b)))).toEqual([]);
  });
});
