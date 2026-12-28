import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { labelLines, textWidth } from "../src/core/scene";
import type { SceneNode, TextNode } from "../src/core/scene";
import type { ChartConfig, ChartKind } from "../src/core/types";

/** A label with a line break is taller than one line; the layouts that stack or place labels must say so. */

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

describe("multi-line labels in treemap tiles and scatter points", () => {
  it("a treemap tile name with a line break does not print over the tile's value", () => {
    const cfg = cfgOf("treemap");
    cfg.data.categories[0] = "Cloud\nPlatform";
    const nodes = buildChart(cfg).nodes;
    const label = nodes.find((n) => (n as { name?: string }).name === "tile-0-label") as TextNode;
    const value = nodes.find((n) => (n as { name?: string }).name === "tile-0-value") as TextNode;
    expect(label && value, "tile 0 carries a name and a value").toBeTruthy();
    expect(ink(label).y1, "the name's last line ends above the value line").toBeLessThanOrEqual(ink(value).y0 + 0.5);
  });

  it("a one-line treemap tile is laid out as before", () => {
    const nodes = buildChart(cfgOf("treemap", { style: { fontSize: 10 } })).nodes;
    const value = nodes.find((n) => (n as { name?: string }).name === "tile-0-value") as TextNode;
    const label = nodes.find((n) => (n as { name?: string }).name === "tile-0-label") as TextNode;
    expect(value.y - label.y).toBeCloseTo(10 * 1.4 - 2, 6);
    expect(label.h).toBeCloseTo(13, 6);
  });

  it("a scatter point label with a line break stays clear of the x-axis numbers", () => {
    const cfg = cfgOf("scatter", { width: 300, height: 200 });
    cfg.data.categories = cfg.data.categories.map((c) => `${c}\nsecond line`);
    const nodes = buildChart(cfg).nodes;
    const axis = texts(nodes).filter((t) => t.name === "x-axis");
    const hits: string[] = [];
    const points = texts(nodes).filter((t) => /^label-/.test(t.name ?? ""));
    expect(
      axis.length * points.length,
      "set-up: no x-axis numbers or no point labels, so nothing can clash",
    ).toBeGreaterThan(0);
    for (const l of points) {
      const a = ink(l);
      for (const x of axis) {
        const b = ink(x);
        if (Math.min(a.x1, b.x1) - Math.max(a.x0, b.x0) > 1 && Math.min(a.y1, b.y1) - Math.max(a.y0, b.y0) > 1)
          hits.push(`${l.name} over x-axis "${x.text}"`);
      }
    }
    expect(hits).toEqual([]);
  });
});
