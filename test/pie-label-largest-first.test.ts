import { describe, it, expect } from "vitest";
import { inkBoxOf } from "../src/core/layout/pie-leaders";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { textWidth, type LineNode, type SceneNode, type TextNode } from "../src/core/scene";
import { neighbourBudget, type LabelAnchor } from "../src/core/layout/pie-labels";
import { MIN_LABEL_FS } from "../src/core/layout/frame";

/**
 * The largest share keeps its name; a wedge is not left unnamed while there is room.
 *
 * Nord 45, Syd 30, Øst 20, Vest 3, Udland 2 drew the 3% and the 2% wedges with no
 * name anywhere. Each outside label was given the gap to its NEAREST neighbour,
 * so a colliding pair both fell under the minimum size and BOTH went — "the
 * smallest slices lose their labels first" never ran, and a 0.05% sliver took
 * the 1% label beside it.
 */
const NAMES = ["Nord", "Syd", "Øst", "Vest", "Udland", "Ukendt", "Andet", "Mere", "Sidste", "Ti"];
const pie = (values: number[], extra: Partial<ChartConfig> = {}, width = 720, height = 405): ChartConfig =>
  ({
    kind: "pie",
    width,
    height,
    title: "Omsætning",
    data: { categories: values.map((_, i) => NAMES[i] ?? `K${i}`), series: [{ name: "V", values }] },
    ...extra,
  }) as ChartConfig;

const textsOf = (nodes: SceneNode[], re: RegExp): TextNode[] =>
  nodes.filter((n): n is TextNode => n.kind === "text" && re.test(n.name ?? "") && !!n.text);
const labelsOf = (cfg: ChartConfig): TextNode[] => textsOf(buildChart(cfg).nodes, /^label-/);
/** The slice index a label belongs to, from its name. */
const sliceOf = (l: TextNode) => Number(l.name!.replace("label-", ""));
const named = (cfg: ChartConfig, name: string) => labelsOf(cfg).some((l) => l.text.startsWith(name));

/** Painted extent, the model `inkClashes` in the crowding test uses. */
const ink = (t: TextNode) => {
  const w = textWidth(t.text, t.fontSize, t.bold);
  const x = t.align === "right" ? t.x + t.w - w : t.align === "center" ? t.x + (t.w - w) / 2 : t.x;
  const base = t.y + t.h / 2 + t.fontSize * 0.36;
  return { x0: x, y0: base - t.fontSize * 0.8, x1: x + w, y1: base + t.fontSize * 0.21 };
};
const clashes = (labels: TextNode[]): number => {
  let n = 0;
  for (let i = 0; i < labels.length; i++)
    for (let j = i + 1; j < labels.length; j++) {
      const a = ink(labels[i]);
      const b = ink(labels[j]);
      if (Math.min(a.x1, b.x1) - Math.max(a.x0, b.x0) > 0 && Math.min(a.y1, b.y1) - Math.max(a.y0, b.y0) > 0) n++;
    }
  return n;
};
const centreY = (t: TextNode) => t.y + t.h / 2;

describe("the largest share keeps its name", () => {
  it("names the 3% and the 2% slice beside each other", () => {
    const cfg = pie([45, 30, 20, 3, 2]);
    expect(named(cfg, "Vest"), "the 3% slice has no name").toBe(true);
    expect(named(cfg, "Udland"), "the 2% slice has no name").toBe(true);
    expect(labelsOf(cfg).length).toBe(5);
  });

  it("keeps the 1% label when a 0.05% sliver stands beside it", () => {
    const cfg = pie([45, 30, 20, 3, 1, 0.05]);
    expect(named(cfg, "Vest")).toBe(true);
    expect(named(cfg, "Udland"), "the 1% label went with the sliver").toBe(true);
  });

  it("drops the smaller of two that cannot both stand, never the larger", () => {
    // 97 / 1 / 1 / 0.5 / 0.5: four slivers in 3.5 degrees. Whatever is dropped,
    // a dropped label never has a larger share than a label that is kept.
    const cfg = pie([97, 1, 1, 0.5, 0.5]);
    const shown = new Set(labelsOf(cfg).map(sliceOf));
    const values = [97, 1, 1, 0.5, 0.5];
    for (let d = 0; d < values.length; d++)
      if (!shown.has(d))
        for (const k of shown) expect(values[k], `slice ${d} lost to a smaller ${k}`).toBeGreaterThanOrEqual(values[d]);
    expect(shown.size, "nothing could be placed").toBeGreaterThanOrEqual(3);
  });

  it("holds for a doughnut, an exploded pie and every label content", () => {
    const base = pie([45, 30, 20, 3, 2]);
    expect(named({ ...base, kind: "doughnut" } as ChartConfig, "Udland")).toBe(true);
    expect(named({ ...base, pie: { explode: [3, 4] } } as ChartConfig, "Udland")).toBe(true);
    for (const content of [["value"], ["percent"], ["category"], ["category", "value"]] as const) {
      const cfg = pie([45, 30, 20, 3, 2], { decorations: { labelContent: [...content] } } as Partial<ChartConfig>);
      const shown = new Set(labelsOf(cfg).map(sliceOf));
      expect([...shown].sort(), `${content.join("+")} left a wedge without its label`).toEqual([0, 1, 2, 3, 4]);
    }
  });
});

describe("a label that moves to make room stays honest", () => {
  const cfg = pie([30, 20, 10, 8, 7, 6, 5, 4, 3, 2, 1, 1, 1, 1, 1]);

  it("never goes below the floor and never lies over another label", () => {
    const labels = labelsOf(cfg);
    for (const l of labels) expect(l.fontSize, l.text).toBeGreaterThanOrEqual(MIN_LABEL_FS);
    expect(clashes(labels)).toBe(0);
  });

  it("keeps its slice's order down its side, so no name sits beside another wedge", () => {
    const s = buildChart(cfg);
    const wedges = s.nodes.filter((n) => n.kind === "wedge") as { startAngle: number; endAngle: number }[];
    const outside = textsOf(s.nodes, /^label-/).filter((l) => l.align !== "center");
    for (const right of [true, false]) {
      const side = outside.filter((l) => (l.align === "left") === right);
      // Slice order is clockwise from 12: down the right side, up the left.
      const order = [...side].sort((a, b) => sliceOf(a) - sliceOf(b));
      const ys = order.map(centreY);
      const ok = right ? ys.every((y, i) => !i || y >= ys[i - 1]) : ys.every((y, i) => !i || y <= ys[i - 1]);
      expect(ok, `${right ? "right" : "left"} side out of order: ${order.map((l) => l.text)}`).toBe(true);
    }
    expect(wedges.length).toBe(15);
  });

  it("has no leader where it would be a speck: the label right above its slice (nit 14)", () => {
    // "e 2%" stands 0.4 pt from the end of its radial leader; that line is under 2 pt, so it is left out, and the label stays.
    const s = buildChart(pie([45, 30, 20, 3, 2]));
    expect(textsOf(s.nodes, /^label-4$/)).toHaveLength(1);
    expect(s.nodes.find((n) => n.kind === "line" && n.name === "leader-4")).toBeUndefined();
  });

  it("is joined to its wedge by a leader that ends at the label", () => {
    // Was asserted on "e 2%" (slice 4), whose leader is that speck; "d 3%" (slice 3) has a real one and keeps it.
    const s = buildChart(pie([45, 30, 20, 3, 2]));
    const label = textsOf(s.nodes, /^label-3$/)[0];
    const leader = s.nodes.find((n) => n.kind === "line" && n.name === "leader-3") as LineNode;
    expect(leader, "the moved label has no leader").toBeDefined();
    // Where the leader stops is the label's near end or, for a label above or below its wedge, its bottom or
    // top edge: within a few points of the ink, and never inside it.
    const box = inkBoxOf(label);
    const dx = Math.max(box.x0 - leader.x2, 0, leader.x2 - box.x1);
    const dy = Math.max(box.y0 - leader.y2, 0, leader.y2 - box.y1);
    expect(Math.hypot(dx, dy), "the leader stops at the label").toBeLessThan(4);
    expect(Math.hypot(dx, dy), "the leader does not enter the ink").toBeGreaterThan(0);
  });

  it("stays inside the chart on a narrow and on a small frame", () => {
    for (const [w, h] of [
      [120, 300],
      [240, 160],
      [480, 300],
    ]) {
      const c = pie([45, 30, 20, 3, 2], {}, w, h);
      for (const l of labelsOf(c)) {
        expect(l.y, `${l.text} ${w}x${h}`).toBeGreaterThanOrEqual(-0.5);
        expect(l.y + l.h, `${l.text} ${w}x${h}`).toBeLessThanOrEqual(h + 0.5);
      }
    }
  });
});

describe("what it leaves alone", () => {
  it("a pie whose labels already clear each other is untouched: radial leaders, full size", () => {
    const s = buildChart(pie([40, 25, 15, 12, 8]));
    const labels = textsOf(s.nodes, /^label-/);
    expect(labels.length).toBe(5);
    const leaders = s.nodes.filter((n): n is LineNode => n.kind === "line" && /^leader-/.test(n.name ?? ""));
    // A radial leader runs out from the ring's centre: its two ends are collinear with it.
    const wedge = s.nodes.find((n) => n.kind === "wedge") as { cx: number; cy: number };
    for (const l of leaders) {
      const cross = (l.x1 - wedge.cx) * (l.y2 - wedge.cy) - (l.y1 - wedge.cy) * (l.x2 - wedge.cx);
      expect(Math.abs(cross), l.name).toBeLessThan(1e-6 * 1e4);
    }
  });

  it("the budget of a collision-free set is what it was: the nearest neighbour sets the size", () => {
    const anchors: LabelAnchor[] = [
      { y: 100, right: true, span: 20 },
      { y: 112, right: true, span: 10 },
      { y: 300, right: true, span: 20 },
      { y: 101, right: false, span: 5 },
    ];
    // Right side: 100 and 112 are 12 apart; 12 / 1.25 = 9.6. 300 is alone on its side of the gap.
    expect(neighbourBudget(anchors, 10, 1.25)).toEqual([9.6, 9.6, 10, 10]);
  });
});

describe("the gauge's labels, which cannot move", () => {
  it("keeps the larger of a colliding pair and drops the smaller", () => {
    // Two labels 3pt apart on one side: both used to fall under the floor and go.
    const anchors: LabelAnchor[] = [
      { y: 100, right: true, span: 20 },
      { y: 103, right: true, span: 5 },
      { y: 300, right: true, span: 40 },
    ];
    const budget = neighbourBudget(anchors, 10, 1.5);
    expect(budget[0], "the larger label went with the smaller").not.toBeNull();
    expect(budget[1], "two labels 3pt apart are both kept").toBeNull();
    expect(budget[2]).toBe(10);
  });

  it("a pair 4pt apart keeps exactly one, and nothing is drawn below the floor", () => {
    const anchors: LabelAnchor[] = [
      { y: 100, right: true, span: 20 },
      { y: 104, right: true, span: 15 },
    ];
    const budget = neighbourBudget(anchors, 10, 1.25);
    for (const b of budget) if (b !== null) expect(b).toBeGreaterThanOrEqual(MIN_LABEL_FS);
    expect(budget.filter((b) => b !== null).length, "one of two labels 4pt apart stands").toBe(1);
    expect(budget[0]).not.toBeNull();
  });
});

describe("a pie label cut short", () => {
  it("never keeps half an emoji", () => {
    for (const [width, height] of [
      [160, 120],
      [200, 150],
      [240, 160],
    ]) {
      const s = buildChart({
        kind: "pie",
        width,
        height,
        data: {
          categories: Array.from({ length: 8 }, (_, i) => `${"🍕".repeat(6)} Pizza${i}`),
          series: [{ name: "S", values: [22, 18, 15, 12, 11, 9, 7, 6] }],
        },
      } as ChartConfig);
      for (const n of s.nodes) if (n.kind === "text") expect(n.text).not.toMatch(/\p{Surrogate}/u);
    }
  });
});

describe("over many pies, a larger share is rarely left out for a smaller one", () => {
  /** A small seeded generator, so a failure names a case that can be drawn again. */
  const rng = (seed: number) => () => (seed = (seed * 48271) % 2147483647) / 2147483647;
  const skipped = (cfg: ChartConfig) => {
    const values = cfg.data.series[0].values as number[];
    const has = new Set(labelsOf(cfg).map(sliceOf));
    return values.some((v, i) => !has.has(i) && values.some((w, j) => has.has(j) && v > w * 1.0001));
  };

  it("pies and doughnuts of large, small and tiny slices", () => {
    const bad: number[][] = [];
    for (let seed = 1; seed <= 600; seed++) {
      const r = rng(seed * 7919);
      const pick = () => [20 + Math.floor(r() * 41), 1 + Math.floor(r() * 8), (1 + Math.floor(r() * 30)) / 10];
      const values = Array.from({ length: 4 + Math.floor(r() * 6) }, () => pick()[Math.floor(r() * 3)]).sort(
        (a, b) => b - a,
      );
      const [w, h] = [
        [360, 240],
        [480, 300],
        [720, 405],
        [960, 540],
      ][Math.floor(r() * 4)];
      if (skipped(pie(values, r() < 0.5 ? { kind: "doughnut" } : {}, w, h))) bad.push(values);
    }
    // Where the larger name would cost the others much of their size, the smaller one stands instead.
    expect(bad.length).toBeLessThan(5);
  });

  it("but not by drawing a whole side of the ring much smaller", () => {
    const names = ["Other", "Asia Pacific region", "DK", "Services and support", "A", "Benelux", "North America"];
    const more = ["Rest of world", "EMEA", "Other 9", "Asia Pacific region 10", "DK 11", "Services and support 12"];
    const categories = [...names, ...more, "A 13", "Benelux 14", "North America 15"];
    const values = [1, 2, 4, 44, 64, 11, 4, 26, 4, 2, 59, 19, 8, 6, 48, 37];
    const nodes = buildChart({
      kind: "doughnut",
      width: 640,
      height: 240,
      data: { categories, series: [{ name: "S", values }] },
      style: { fontSize: 12 },
      decorations: { segmentLabels: true },
    } as ChartConfig).nodes;
    const sizes = nodes.filter((n): n is TextNode => n.kind === "text" && /^label-/.test(n.name ?? ""));
    expect(Math.min(...sizes.map((t) => t.fontSize))).toBeGreaterThan(10);
  });
});
