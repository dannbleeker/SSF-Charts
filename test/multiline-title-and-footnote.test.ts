import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { CHART_KINDS, sampleConfig } from "../src/core/samples";
import { labelLines, textWidth } from "../src/core/scene";
import type { SceneNode, TextNode } from "../src/core/scene";
import type { ChartConfig, ChartKind } from "../src/core/types";

/**
 * A title or footnote that holds a line break is taller than the one line the
 * frame reserved for it, and used to be drawn over the chart (title) or grown
 * UP into the axis (footnote). Every kind reserves the extra lines now.
 */

/** The ink box of a text node, one line per break. */
function ink(t: TextNode) {
  const lines = labelLines(t.text);
  const w = Math.max(...lines.map((l) => textWidth(l, t.fontSize, t.bold)));
  const x = t.align === "right" ? t.x + t.w - w : t.align === "center" ? t.x + (t.w - w) / 2 : t.x;
  const H = lines.length * t.fontSize * 1.2;
  const y0 = t.valign === "top" ? t.y : t.valign === "bottom" ? t.y + t.h - H : t.y + t.h / 2 - H / 2;
  return { x0: x, x1: x + w, y0: y0 + t.fontSize * 0.1, y1: y0 + H - t.fontSize * 0.1 };
}
const texts = (nodes: SceneNode[]) => nodes.filter((n): n is TextNode => n.kind === "text" && !!(n as TextNode).text);
const cfgOf = (kind: ChartKind, over: Record<string, unknown> = {}) =>
  ({ ...JSON.parse(JSON.stringify(sampleConfig(kind))), width: 480, height: 300, ...over }) as ChartConfig;

/** What a multi-line text box runs into: other text ink and any rect it overlaps by more than a point. */
function collisions(target: TextNode, nodes: SceneNode[]): string[] {
  const a = ink(target);
  const hits: string[] = [];
  for (const n of nodes) {
    if (n === (target as SceneNode)) continue;
    let b: { x0: number; x1: number; y0: number; y1: number } | null = null;
    if (n.kind === "text" && (n as TextNode).text) b = ink(n as TextNode);
    else if (n.kind === "rect" && n.w > 0 && n.h > 0) b = { x0: n.x, x1: n.x + n.w, y0: n.y, y1: n.y + n.h };
    if (!b) continue;
    const ow = Math.min(a.x1, b.x1) - Math.max(a.x0, b.x0);
    const oh = Math.min(a.y1, b.y1) - Math.max(a.y0, b.y0);
    if (ow > 1 && oh > 1.5) hits.push(`${(n as { name?: string }).name}(${oh.toFixed(1)}pt)`);
  }
  return hits;
}

describe("a title or footnote with line breaks", () => {
  it("a 3-line title does not run into the chart, in any kind", () => {
    const bad: string[] = [];
    for (const { kind } of CHART_KINDS) {
      const cfg = cfgOf(kind, { title: "Revenue by segment\nFY2025, EUR million\nSource: finance" });
      const nodes = buildChart(cfg).nodes;
      const title = texts(nodes).find((t) => t.name === "title");
      if (!title) continue;
      const hits = collisions(title, nodes);
      if (hits.length) bad.push(`${kind}: title over ${hits.slice(0, 3).join(", ")}`);
    }
    expect(bad).toEqual([]);
  });

  it("a 2-line footnote does not run into the chart, in any kind", () => {
    const bad: string[] = [];
    for (const { kind } of CHART_KINDS) {
      const cfg = cfgOf(kind, { footnote: "Source: finance, restated\nNote: FY2024 excludes the disposal" });
      const nodes = buildChart(cfg).nodes;
      const foot = texts(nodes).find((t) => t.name === "footnote");
      if (!foot) continue;
      const hits = collisions(foot, nodes);
      if (hits.length) bad.push(`${kind}: footnote over ${hits.slice(0, 3).join(", ")}`);
    }
    expect(bad).toEqual([]);
  });

  it.each([
    ["bump", { bump: true }],
    ["slope", { slope: true }],
    ["sparkline", { sparkline: true }],
  ])("a 2-line footnote does not run into a %s chart", (_, decorations) => {
    const data = {
      categories: ["Q1", "Q2", "Q3"],
      series: [
        { name: "A", values: [1, 2, 3] },
        { name: "B", values: [2, 3, 1] },
        { name: "C", values: [3, 1, 2] },
      ],
    };
    const footnote = "Source: finance, restated\nNote: FY2024 excludes the disposal";
    const { nodes } = buildChart(cfgOf("line", { data, decorations, footnote }));
    const foot = texts(nodes).find((t) => t.name === "footnote")!;
    expect(collisions(foot, nodes)).toEqual([]);
    const top = ink(foot).y0;
    for (const n of nodes) if (n.kind === "line") expect(Math.max(n.y1, n.y2)).toBeLessThan(top);
    for (const n of nodes) if (n.kind === "ellipse") expect(n.cy + n.ry).toBeLessThan(top);
  });

  it("a single-line title and footnote are placed exactly as before", () => {
    const nodes = buildChart(cfgOf("clustered", { title: "T", footnote: "F", style: { fontSize: 10 } })).nodes;
    const title = texts(nodes).find((t) => t.name === "title")!;
    const foot = texts(nodes).find((t) => t.name === "footnote")!;
    expect([title.y, title.h]).toEqual([0, 16]);
    expect([foot.y, foot.h]).toEqual([300 - 11.5, 11]);
  });
});
