import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { labelLines, textWidth, type SceneNode, type TextNode } from "../src/core/scene";
import type { ChartConfig, ChartKind } from "../src/core/types";

/** A text of n lines stands 1.2 font sizes a line past the first. */
const inkLines = (s: string) => 1 + (labelLines(s).length - 1) * 1.2;

const COLUMNS = /^(x|y|size|start|end|min|q1|median|q3|max|open|high|low|close|target|owner|remark|milestone)$/i;

/** `kind`'s sample with a second line under every category and series name. */
function twoLines(kind: ChartKind, W: number, H: number, fontSize?: number, segments = false): ChartConfig {
  const cfg = structuredClone(sampleConfig(kind));
  cfg.data.categories = cfg.data.categories.map((c) => `${c}\nmore`);
  cfg.data.series = cfg.data.series.map((s) => (COLUMNS.test(s.name) ? s : { ...s, name: `${s.name}\nmore` }));
  if (segments) cfg.decorations = { ...cfg.decorations, segmentLabels: true, labelContent: ["category", "value"] };
  cfg.width = W;
  cfg.height = H;
  if (fontSize) cfg.style = { ...cfg.style, fontSize };
  return cfg;
}

const texts = (nodes: SceneNode[]) => nodes.filter((n): n is TextNode => n.kind === "text" && !n.rotate);

/** Where a text's letters stand, every line of it. */
function ink(n: TextNode) {
  const w = Math.max(...labelLines(n.text).map((l) => textWidth(l, n.fontSize, !!n.bold)));
  const h = n.fontSize * (inkLines(n.text) - 0.1);
  const x = n.align === "left" ? n.x : n.align === "right" ? n.x + n.w - w : n.x + (n.w - w) / 2;
  const y = n.valign === "top" ? n.y : n.valign === "bottom" ? n.y + n.h - h : n.y + (n.h - h) / 2;
  return { x, y, w, h };
}

/** The pairs of `nodes` whose letters stand on each other. */
function struck(nodes: TextNode[]): string[] {
  const boxes = nodes.map(ink);
  const out: string[] = [];
  boxes.forEach((a, i) =>
    boxes.slice(i + 1).forEach((b, k) => {
      if (a.x < b.x + b.w - 1 && b.x < a.x + a.w - 1 && a.y < b.y + b.h - 1 && b.y < a.y + a.h - 1)
        out.push(`${nodes[i].name} on ${nodes[i + 1 + k].name}`);
    }),
  );
  return out;
}

const KINDS = [
  ["stacked", "clustered", "waterfall", "mekko", "line", "area", "butterfly", "gantt", "combo"],
  ["pie", "doughnut", "radar", "heatmap", "tilemap", "funnel", "waffle", "sunburst", "treemap", "violin"],
].flat() as ChartKind[];

describe("a label with a line break", () => {
  it.each(KINDS)("has a box that holds all its lines (%s)", (kind) => {
    for (const horizontal of [false, true]) {
      const cfg = { ...twoLines(kind, 720, 480, undefined, true), horizontal };
      cfg.decorations = { ...cfg.decorations, callouts: [{ text: "one\ntwo", category: 1 }] };
      for (const n of texts(buildChart(cfg).nodes).filter((t) => labelLines(t.text).length > 1))
        expect(n.h, `${n.name}`).toBeGreaterThanOrEqual(n.fontSize * (inkLines(n.text) - 0.1) - 0.01);
    }
  });

  it.each(["radar", "sunburst", "funnel"] as ChartKind[])("stays on the chart (%s)", (kind) => {
    for (const fontSize of [10, 18]) {
      const cfg = twoLines(kind, 480, 300, fontSize);
      for (const n of texts(buildChart(cfg).nodes)) {
        const b = ink(n);
        expect(b.y + b.h, `${n.name} at ${fontSize}pt`).toBeLessThanOrEqual(cfg.height + 1);
        expect(b.y, `${n.name} at ${fontSize}pt`).toBeGreaterThanOrEqual(-1);
      }
    }
  });

  it.each(["butterfly", "gantt", "radar", "heatmap", "sunburst"] as ChartKind[])(
    "keeps off the name in the next row (%s)",
    (kind) => {
      const names = texts(buildChart(twoLines(kind, 240, 180, 18)).nodes).filter((n) =>
        /^(category|row|label)-/.test(n.name ?? ""),
      );
      expect(struck(names)).toEqual([]);
    },
  );

  it.each(["stacked", "clustered", "mekko", "butterfly", "waterfall"] as ChartKind[])(
    "keeps a bar's two-line number off the next one (%s)",
    (kind) => {
      for (const horizontal of [false, true]) {
        const cfg = { ...twoLines(kind, 480, 300, 16, true), horizontal };
        const values = texts(buildChart(cfg).nodes).filter((n) => /^label-/.test(n.name ?? ""));
        expect(struck(values), horizontal ? "sideways" : "upright").toEqual([]);
      }
    },
  );
});
