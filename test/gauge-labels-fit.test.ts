import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { textWidth, type SceneNode, type TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/**
 * A gauge is a semi-circle doughnut. Its slice names run away from the arc to
 * the frame's edge on their own side; they were clamped into the frame instead,
 * so two names too wide for it slid across the middle and were drawn through each
 * other, and a name the centre total or the frame left no room for was dropped
 * with its leader stub still on the slide.
 */
interface Opts {
  width: number;
  height: number;
  fs?: number;
  title?: string;
  locale?: string;
  content?: string[];
  long?: boolean;
  decimals?: number;
}
const gauge = (values: number[], o: Opts): ChartConfig => {
  const base: any = sampleConfig("doughnut");
  return {
    ...base,
    width: o.width,
    height: o.height,
    title: o.title,
    footnote: undefined,
    style: { ...(base.style ?? {}), fontSize: o.fs ?? 12 },
    numberFormat: o.locale || o.decimals != null ? { locale: o.locale, decimals: o.decimals } : undefined,
    pie: { semi: true },
    decorations: {
      ...(base.decorations ?? {}),
      segmentLabels: true,
      labelContent: o.content ?? ["category", "percent"],
    },
    data: {
      categories: values.map((_, i) => (o.long ? `Category number ${i + 1}` : `C${i + 1}`)),
      series: [{ name: "S", values }],
    },
  } as ChartConfig;
};
const ink = (t: TextNode) => {
  const w = textWidth(t.text, t.fontSize, t.bold);
  const x = t.align === "right" ? t.x + t.w - w : t.align === "center" ? t.x + (t.w - w) / 2 : t.x;
  const mid = t.y + t.h / 2;
  return { x0: x, x1: x + w, y0: mid - t.fontSize * 0.44, y1: mid + t.fontSize * 0.57 };
};
const labelsOf = (nodes: SceneNode[]) =>
  nodes.filter((n): n is TextNode => n.kind === "text" && /^label-/.test(n.name ?? ""));
const leadersOf = (nodes: SceneNode[]) => nodes.filter((n) => /^leader-/.test((n as { name?: string }).name ?? ""));
const overlaps = (labels: TextNode[]) => {
  const out: string[] = [];
  for (let i = 0; i < labels.length; i++)
    for (let j = i + 1; j < labels.length; j++) {
      const a = ink(labels[i]);
      const b = ink(labels[j]);
      if (Math.min(a.x1, b.x1) - Math.max(a.x0, b.x0) > 0.5 && Math.min(a.y1, b.y1) - Math.max(a.y0, b.y0) > 0.5)
        out.push(`${labels[i].name} x ${labels[j].name}`);
    }
  return out;
};
const orphanLeaders = (nodes: SceneNode[]) => {
  const names = new Set(nodes.map((n) => (n as { name?: string }).name));
  return leadersOf(nodes)
    .map((n) => (n as { name: string }).name)
    .filter((n) => !names.has(n.replace("leader-", "label-")));
};

describe("gauge slice labels", () => {
  it("two long names that cannot both fit the width are not drawn through each other", () => {
    const sc = buildChart(
      gauge([2, 1e9, 1e9], {
        width: 160,
        height: 120,
        fs: 18,
        locale: "de-DE",
        content: ["category", "value", "percent"],
        long: true,
      }),
    );
    const labels = labelsOf(sc.nodes);
    expect(overlaps(labels)).toEqual([]);
    for (const l of labels) {
      const b = ink(l);
      expect(b.x0, l.name).toBeGreaterThanOrEqual(-1);
      expect(b.x1, l.name).toBeLessThanOrEqual(160 + 1);
    }
    // The left name stays left of the middle and the right one right of it.
    for (const l of labels) expect(l.align === "left" ? l.x >= 80 - 1 : l.x + l.w <= 80 + 1, l.name).toBe(true);
  });

  it("a short gauge's labels stay on the canvas and clear of each other", () => {
    for (const title of [undefined, "A title"]) {
      const sc = buildChart(
        gauge([0.4, 10], {
          width: 300,
          height: 60,
          fs: 24,
          title,
          decimals: 0,
          content: ["category", "value", "percent"],
        }),
      );
      const labels = labelsOf(sc.nodes);
      expect(overlaps(labels)).toEqual([]);
      for (const l of labels) {
        const b = ink(l);
        expect(b.y0, l.name).toBeGreaterThanOrEqual(-1);
        expect(b.y1, l.name).toBeLessThanOrEqual(60 + 1);
      }
    }
  });

  it("300x200 with two long names: every leader has its name", () => {
    const base = gauge([50, 50], { width: 300, height: 200 });
    (base as any).data.categories = ["Enterprise customers", "Small business customers"];
    const sc = buildChart(base);
    expect(orphanLeaders(sc.nodes)).toEqual([]);
  });

  it("a name the centre total wins over takes its leader with it", () => {
    const sc = buildChart(
      gauge([5, 0, 0.4, 0.4, 0, 0.4, 1, 1000, 12345.678, 0, 0.4], { width: 80, height: 60, fs: 18, long: true }),
    );
    expect(orphanLeaders(sc.nodes)).toEqual([]);
  });

  it("an ordinary gauge keeps every leader and name where they were", () => {
    const sc = buildChart(gauge([40, 35, 25], { width: 480, height: 300 }));
    expect(labelsOf(sc.nodes)).toHaveLength(3);
    expect(leadersOf(sc.nodes)).toHaveLength(3);
  });
});
