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

const texts = (nodes: SceneNode[]) => nodes.filter((n): n is TextNode => n.kind === "text");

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

/** `kind`'s sample, or `data`, with more laid over it: the cases round 218 found. */
function made(kind: ChartKind, W: number, H: number, more: Partial<ChartConfig> = {}): ChartConfig {
  return { ...structuredClone(sampleConfig(kind)), ...more, width: W, height: H };
}

const named = (cfg: ChartConfig, of: (s: string) => string) => {
  cfg.data.categories = cfg.data.categories.map(of);
  return cfg;
};

const lineData = (names: string[], values: number[][], categories: string[]) => ({
  categories,
  series: names.map((name, i) => ({ name, values: values[i] })),
});

const SHOWN = { segmentLabels: true, labelContent: ["series", "value"] as ("series" | "value")[] };

const CASES: [string, ChartConfig][] = [
  [
    "a line's point label under the title",
    {
      kind: "line",
      width: 480,
      height: 260,
      title: "Combined revenue and gross margin for the full year, all markets, m DKK",
      data: lineData(["Gross\nmargin %"], [[100, 95, 80]], ["Q1", "Q2", "Q3"]),
      decorations: SHOWN,
    },
  ],
  [
    "a combo line label at a set maximum",
    {
      kind: "combo",
      width: 480,
      height: 220,
      scale: { min: 0, max: 100 },
      data: {
        categories: ["A", "B", "C"],
        series: [
          { name: "Rev", values: [50, 60, 70] },
          { name: "Gross\nmargin", type: "line", values: [80, 95, 100] },
        ],
      },
      decorations: SHOWN,
    },
  ],
  [
    "a sideways combo's line labels",
    {
      kind: "combo",
      horizontal: true,
      width: 480,
      height: 300,
      data: {
        categories: Array.from({ length: 18 }, (_, i) => `M${i + 1}`),
        series: [
          { name: "Rev", values: Array.from({ length: 18 }, (_, i) => 50 + i) },
          { name: "Gross\nmargin", type: "line", values: Array.from({ length: 18 }, (_, i) => 80 + (i % 3)) },
        ],
      },
      decorations: SHOWN,
    },
  ],
  [
    "a slope chart's names",
    {
      kind: "line",
      width: 480,
      height: 300,
      data: lineData(
        ["North\nregion", "South\nregion", "East\nregion"],
        [
          [40, 50],
          [42, 52],
          [10, 20],
        ],
        ["2022", "2023"],
      ),
      decorations: { slope: true },
    },
  ],
  [
    "a bump chart's period headers",
    {
      kind: "line",
      width: 480,
      height: 200,
      data: lineData(
        ["A", "B", "C"],
        [
          [9, 8, 7],
          [5, 6, 8],
          [1, 2, 3],
        ],
        ["Q1\nFY24", "Q2\nFY24", "Q3\nFY24"],
      ),
      decorations: { bump: true },
    },
  ],
  ["a heatmap's column names", named(made("heatmap", 480, 300), (c) => `${c}\n2025`)],
  ["a waffle's legend", named(made("waffle", 480, 300), (c) => `${c}\nmore`)],
  ["a doughnut's outside labels", named(made("doughnut", 480, 320), (c) => `${c}\nsecond\nthird`)],
  ["a pie's outside labels", named(made("pie", 480, 320), (c) => `${c}\nsecond\nthird`)],
];

describe("a label with a line break, in the places round 218 found", () => {
  it.each(CASES)("stays on the chart and off the other text: %s", (_name, cfg) => {
    const found = texts(buildChart(cfg).nodes);
    for (const n of found) {
      const b = ink(n);
      expect(b.y, n.name).toBeGreaterThanOrEqual(-1);
      expect(b.y + b.h, n.name).toBeLessThanOrEqual(cfg.height + 1);
    }
    expect(struck(found)).toEqual([]);
  });

  /** A text whose letters a mark drawn after it stands on. */
  const covered = (cfg: ChartConfig, marks: RegExp) => {
    const nodes = buildChart(cfg).nodes;
    return nodes.flatMap((n, i) => {
      if (n.kind !== "text") return [];
      const t = ink(n);
      const over = nodes
        .slice(i + 1)
        .some(
          (r) =>
            r.kind === "rect" &&
            marks.test(r.name ?? "") &&
            t.x < r.x + r.w - 1 &&
            r.x < t.x + t.w - 1 &&
            t.y < r.y + r.h - 1 &&
            r.y < t.y + t.h - 1,
        );
      return over ? [n.name] : [];
    });
  };

  it("keeps a heatmap's column names clear of its cells", () => {
    expect(
      covered(
        named(made("heatmap", 480, 300), (c) => `${c}\n2025`),
        /cell/,
      ),
    ).toEqual([]);
  });

  it("keeps a gantt's bracket names clear of the bracket", () => {
    const cfg = structuredClone(sampleConfig("gantt"));
    for (const s of cfg.data.series) if (/bracket/i.test(s.name)) s.name = `${s.name}\nmore`;
    cfg.data.categories = cfg.data.categories.map((c) => c);
    const nodes = buildChart({ ...cfg, width: 480, height: 300 }).nodes;
    const names = nodes.filter((n): n is TextNode => n.kind === "text" && /^bracket-label/.test(n.name ?? ""));
    for (const n of names) {
      const b = ink(n);
      for (const l of nodes)
        if (l.kind === "line" && /^bracket-\d/.test(l.name ?? "") && n.name?.endsWith(l.name!.slice(8)))
          expect(b.y + b.h).toBeLessThanOrEqual(l.y1 + 1);
    }
  });

  it("keeps a gantt's row text and remarks where no one cell has more lines than two", () => {
    const rows = Array.from({ length: 10 }, (_, i) => `Task ${i}\n(phase)|Ann\nLee|in\nreview`);
    const cfg = structuredClone(sampleConfig("gantt"));
    cfg.data.categories = rows;
    cfg.data.series = cfg.data.series.slice(0, 2).map((s) => ({ ...s, values: rows.map((_, i) => i + 1) }));
    const found = texts(buildChart({ ...cfg, width: 480, height: 300 }).nodes);
    expect(found.filter((n) => n.name?.startsWith("remark")).length).toBeGreaterThan(0);
  });

  /** A value label that reaches from its own bar's edge into the bar, or off a bar its white ink needs. */
  it.each([false, true])("keeps a waterfall's two-line label on or clear of its bar (sideways %s)", (horizontal) => {
    const values = [100, 4, -3, 2, 3, -2, 4, 2];
    const cfg: ChartConfig = {
      kind: "waterfall",
      horizontal,
      width: 480,
      height: horizontal ? 180 : 300,
      data: lineData(
        ["v"],
        [values],
        values.map((_, i) => `South\nAsia ${i}`),
      ),
      decorations: { segmentLabels: true, labelContent: ["category", "value"], categoryAxis: !horizontal },
    };
    const nodes = buildChart(cfg).nodes;
    for (const n of texts(nodes).filter((t) => /^label-\d+$/.test(t.name ?? ""))) {
      const c = n.name!.slice(6);
      const bar = nodes.find((r) => r.kind === "rect" && (r.name ?? "").startsWith(`bar-${c}`));
      if (!bar || bar.kind !== "rect") continue;
      const t = ink(n);
      const inside = t.y >= bar.y - 1 && t.y + t.h <= bar.y + bar.h + 1;
      const clear =
        t.y + t.h <= bar.y + 1 || t.y >= bar.y + bar.h - 1 || t.x >= bar.x + bar.w - 1 || t.x + t.w <= bar.x + 1;
      expect(inside || clear, `${n.name} ${JSON.stringify([t, bar])}`).toBe(true);
    }
  });

  it("keeps a funnel's two-line series name inside its bands, or leaves the names out", () => {
    const values = [100, 90, 80, 70, 60, 50, 45, 40];
    const cfg: ChartConfig = {
      kind: "funnel",
      width: 480,
      height: 260,
      data: lineData(
        ["Deals\nFY26"],
        [values],
        values.map((_, i) => `Stage ${i}`),
      ),
      decorations: { segmentLabels: true, labelContent: ["series", "value"] },
    };
    const nodes = buildChart(cfg).nodes;
    for (const n of texts(nodes).filter((t) => /^stage-value/.test(t.name ?? ""))) {
      const band = nodes.find((r) => r.name === n.name!.replace("stage-value", "stage"));
      if (!band || band.kind !== "rect") continue;
      const t = ink(n);
      expect(t.y >= band.y - 1 && t.y + t.h <= band.y + band.h + 1, `${n.name}`).toBe(true);
    }
  });

  it("keeps a lollipop's two-line label off its dot and the category names", () => {
    const cfg: ChartConfig = {
      kind: "clustered",
      width: 480,
      height: 300,
      data: lineData(
        ["North\nEurope", "Latin\nAmerica"],
        [
          [40, 30, -20, 25],
          [12, 8, 6, 9],
        ],
        ["A", "B", "C", "D"],
      ),
      decorations: { barStyle: "lollipop", segmentLabels: true, labelContent: ["series", "value"] },
    };
    const nodes = buildChart(cfg).nodes;
    expect(nodes.some((d) => d.kind === "ellipse")).toBe(true);
    const found = texts(nodes).filter((t) => /^(label|category)-/.test(t.name ?? ""));
    expect(struck(found)).toEqual([]);
    for (const n of found.filter((t) => /^label-/.test(t.name!))) {
      const t = ink(n);
      for (const d of nodes)
        if (d.kind === "ellipse")
          expect(
            t.x < d.cx + d.rx - 1 &&
              d.cx - d.rx < t.x + t.w - 1 &&
              t.y < d.cy + d.ry - 1 &&
              d.cy - d.ry < t.y + t.h - 1,
            `${n.name} on ${d.name}`,
          ).toBe(false);
    }
  });
});

describe("the further lines of a label are counted where it is placed", () => {
  const over = (a: TextNode, b: TextNode) => struck([a, b]).length > 0;
  const named = (nodes: SceneNode[], re: RegExp) => texts(nodes).filter((n) => re.test(n.name ?? ""));

  it("keeps a waterfall label above its bar clear of the title", () => {
    const cfg: ChartConfig = {
      kind: "waterfall",
      title: "Revenue bridge, price and volume effects",
      width: 320,
      height: 300,
      style: { fontSize: 14 },
      data: {
        categories: ["Start\nFY25\nplan", "Price\nFY25\nplan", "Volume\nFY25\nplan", "Mix\nFY25\nplan", "End"],
        series: [{ name: "Bridge", values: [100, -4, 3, -30, null] }],
      },
      decorations: { segmentLabels: true, totals: true, labelContent: ["category", "value"] },
    };
    const nodes = buildChart(cfg).nodes;
    const title = named(nodes, /^title$/)[0];
    for (const n of named(nodes, /^label-/)) expect(over(n, title), n.name).toBe(false);
  });

  it("keeps bump names clear of the period headers and inside the chart", () => {
    const cfg: ChartConfig = {
      kind: "line",
      title: "Bump",
      width: 480,
      height: 300,
      data: {
        categories: ["January", "February", "March", "April"],
        series: [
          { name: "North\nregion\nand more", values: [1, 2, 1, 2] },
          { name: "South\nregion\nand more", values: [2, 1, 2, 1] },
        ],
      },
      decorations: { bump: true },
    };
    const nodes = buildChart(cfg).nodes;
    const names = named(nodes, /^bump-label-/);
    const heads = named(nodes, /^period-/);
    expect(names.length).toBeGreaterThan(0);
    for (const n of names) {
      expect(ink(n).y + ink(n).h, `${n.name} under the chart`).toBeLessThanOrEqual(300.5);
      for (const h of heads) expect(over(n, h), `${n.name} on ${h.name}`).toBe(false);
    }
  });

  it("keeps slope names inside the chart", () => {
    const cfg: ChartConfig = {
      kind: "line",
      width: 720,
      height: 405,
      title: "Gross margin",
      decorations: { slope: true },
      data: {
        categories: ["2024", "2025"],
        series: [
          { name: "Nordics\nretail", values: [65, 81] },
          { name: "Online\nretail", values: [65, 89] },
        ],
      },
    };
    for (const n of texts(buildChart(cfg).nodes)) expect(ink(n).y + ink(n).h, n.name).toBeLessThanOrEqual(405.5);
  });

  it("keeps every funnel number at a larger size that a smaller one had", () => {
    const at = (w: number, h: number) => {
      const cfg = structuredClone(sampleConfig("funnel"));
      Object.assign(cfg, { width: w, height: h, style: { ...cfg.style, fontSize: 12 } });
      return named(buildChart(cfg).nodes, /^stage-value-/).length;
    };
    expect(at(240, 150)).toBe(5);
  });

  it("puts butterfly headers of two lines inside the chart", () => {
    const cfg = structuredClone(sampleConfig("butterfly"));
    delete cfg.title;
    cfg.data.series = cfg.data.series.map((s, i) => ({ ...s, name: `${i ? "Women" : "Men"}\n(thousands)` }));
    Object.assign(cfg, { width: 480, height: 300 });
    const headers = named(buildChart(cfg).nodes, /^header-/);
    expect(headers).toHaveLength(2);
    for (const n of headers) expect(n.y, n.name).toBeGreaterThanOrEqual(-0.01);
  });

  it("ends a pie's leader outside every line of its name", () => {
    const cfg: ChartConfig = {
      kind: "pie",
      width: 480,
      height: 300,
      data: {
        categories: ["Retail\n(region)", "Core\n(region)", "Online\n(region)", "Other\n(region)"],
        series: [{ name: "R", values: [6, 10, 10, 908] }],
      },
    };
    const nodes = buildChart(cfg).nodes;
    const names = named(nodes, /^label-/).map((n) => ({ n, box: ink(n) }));
    for (const l of nodes)
      if (l.kind === "line" && l.name?.startsWith("leader-"))
        for (const { n, box } of names)
          expect(
            l.x2 > box.x + 1 && l.x2 < box.x + box.w - 1 && l.y2 > box.y + 1 && l.y2 < box.y + box.h - 1,
            `${l.name} ends in ${n.name}`,
          ).toBe(false);
  });
});

/** The texts of `nodes` whose letters leave a chart `W` by `H`. */
const outside = (nodes: TextNode[], W: number, H: number): string[] =>
  nodes.flatMap((n) => {
    const b = ink(n);
    return b.x < -1 || b.y < -0.5 || b.x + b.w > W + 1 || b.y + b.h > H + 0.5 ? [`${n.name} ${n.text}`] : [];
  });

const rects = (nodes: SceneNode[]) => new Map(nodes.flatMap((n) => (n.kind === "rect" ? [[n.name!, n] as const] : [])));

describe("a name of two lines, where a height was asked for one", () => {
  const cascade = (categories: string[], values: number[]): ChartConfig => ({
    kind: "cascade",
    width: 480,
    height: 300,
    title: "T",
    footnote: "F",
    style: { fontSize: 10 },
    data: { categories, series: [{ name: "v", values }] },
  });

  it.each([
    [
      ["Total contacts", "Answered\nby us\nin time", "Solved"],
      [5000, 300, 100],
    ],
    [
      ["Total contacts", "Answered | Dropped\nbefore\nanswer", "Solved | Not\nsolved"],
      [5000, 4990, 30],
    ],
  ])("keeps a cascade's names in their bars or over them (%j)", (categories, values) => {
    const cfg = cascade(categories, values);
    const nodes = buildChart(cfg).nodes;
    const bars = rects(nodes);
    for (const n of texts(nodes)) {
      const at = /^stage-label-(\d+)/.exec(n.name ?? "");
      if (!at) continue;
      const bar = bars.get(`stage-${at[1]}`)!;
      const b = ink(n);
      // In its bar, or wholly over it.
      expect(
        b.y + b.h <= bar.y + 0.5 || (b.y >= bar.y - 0.5 && b.y + b.h <= bar.y + bar.h + 0.5),
        `${n.name} ${n.text}`,
      ).toBe(true);
    }
    const all = texts(nodes).filter((n) => /^(stage|drop)-/.test(n.name ?? ""));
    expect(outside(all, cfg.width, cfg.height)).toEqual([]);
    expect(struck(all)).toEqual([]);
  });

  it("keeps the period names of a slope chart off its points", () => {
    const cfg: ChartConfig = {
      kind: "line",
      width: 240,
      height: 140,
      footnote: "Source: one",
      style: { fontSize: 10 },
      decorations: { slope: true },
      data: {
        categories: ["2022", "2023"],
        series: [
          { name: "Consumer\nmore\nlines", values: [34, 40] },
          { name: "SMB\nmore\nlines", values: [12, 26] },
          { name: "Enterprise\nmore\nlines", values: [28, 31] },
        ],
      },
    };
    expect(struck(texts(buildChart(cfg).nodes)).filter((s) => /category|footnote/.test(s))).toEqual([]);
  });

  it.each([
    [false, 600, 200, 22],
    [true, 160, 240, 26],
  ] as const)("keeps a combo's line name on the chart (sideways %s)", (horizontal, W, H, fontSize) => {
    const cfg = { ...twoLines("combo", W, H, fontSize), horizontal, secondaryAxis: !horizontal };
    const all = texts(buildChart(cfg).nodes);
    expect(
      outside(
        all.filter((n) => /series/.test(n.name ?? "")),
        W,
        H,
      ),
    ).toEqual([]);
    expect(struck(all).filter((s) => /series/.test(s))).toEqual([]);
  });

  it("keeps a scatter's quadrant names in their quadrants", () => {
    const cfg: ChartConfig = {
      kind: "scatter",
      width: 360,
      height: 220,
      data: {
        categories: ["a", "b", "c"],
        series: [
          { name: "x", values: [1, 2, 3] },
          { name: "y", values: [1, 3, 2] },
        ],
      },
      decorations: { quadrants: { x: 2, y: 1.15, labels: ["Stars", "Cows", "Dogs\nexit now", "Question\nmarks"] } },
    };
    const nodes = buildChart(cfg).nodes;
    const zones = rects(nodes);
    for (const n of texts(nodes)) {
      const at = /^quadrant-label-(\d)/.exec(n.name ?? "");
      if (!at) continue;
      const zone = zones.get(`quadrant-${at[1]}`)!;
      expect(n.y + n.h, n.name).toBeLessThanOrEqual(zone.y + zone.h + 0.5);
    }
  });

  it("keeps the label of the highest dot on the chart", () => {
    const cfg = {
      kind: "clustered",
      width: 480,
      height: 300,
      style: { fontSize: 7 },
      decorations: { barStyle: "dot", segmentLabels: true, labelContent: ["series", "value"] },
      data: {
        categories: ["a", "b", "c"],
        series: [
          { name: "Net\nsales", values: [40, 100, 3] },
          { name: "Other", values: [20, 5, 50] },
        ],
      },
    } as unknown as ChartConfig;
    expect(outside(texts(buildChart(cfg).nodes), cfg.width, cfg.height)).toEqual([]);
  });

  it("keeps a line's point label over its own point where there is room", () => {
    const cfg: ChartConfig = {
      kind: "line",
      width: 480,
      height: 300,
      decorations: { segmentLabels: true, labelContent: ["series", "value"] },
      data: {
        categories: ["a", "b", "c"],
        series: [
          { name: "North\nregion", values: [10, 30, 10] },
          { name: "South\nregion", values: [12, 28, 14] },
        ],
      },
    };
    const nodes = buildChart(cfg).nodes;
    const label = texts(nodes).find((n) => n.name === "label-0-2")!;
    const marker = rects(nodes).get("marker-0-2")!;
    expect(label.y + label.h).toBeLessThanOrEqual(marker.y + 1);
  });
});

describe("a waterfall number that does not fit over its bar", () => {
  it("is set inside the bar, at a size that fits it", () => {
    const cfg: ChartConfig = {
      kind: "waterfall",
      width: 480,
      height: 280,
      decorations: { segmentLabels: true },
      waterfall: { totalIndices: [7] },
      data: {
        categories: ["Open", "a", "b", "c", "d", "e", "f", "Total"],
        series: [{ name: "v", values: [-12500000, 1200000, 900000, -800000, 700000, -600000, 500000, 0] }],
      },
    };
    const nodes = buildChart(cfg).nodes;
    const bars = rects(nodes);
    for (const c of [0, 7]) {
      const n = texts(nodes).find((t) => t.name === `label-${c}`)!;
      expect(n.y, n.name).toBeGreaterThanOrEqual(bars.get(`bar-${c}`)!.y - 0.5);
    }
  });
});

describe("a cascade stage name with a line break", () => {
  const stages = ["Total\ncontacts", "Answered\ncalls", "With a\ncase", "Solved in\nsupport"];

  // Rows of numbers and whole names: a break in a name takes neither off its bar.
  it.each([
    [320, 240, undefined],
    [400, 300, undefined],
    [480, 300, 14],
    [240, 200, undefined],
  ])("shows what the name with a space shows (%sx%s at %s)", (width, height, fontSize) => {
    const base: ChartConfig = {
      kind: "cascade",
      width,
      height,
      ...(fontSize && { style: { fontSize } }),
      data: { categories: stages, series: [{ name: "n", values: [4986, 2500, 1500, 900] }] },
    };
    const read = (categories: string[]) =>
      texts(buildChart({ ...base, data: { ...base.data, categories } }).nodes).map((n) => n.text.replace(/\n/g, " "));
    const spaced = read(stages.map((s) => s.replace("\n", " ")));
    const broken = read(stages);
    const numbers = (all: string[]) => all.filter((t) => /%\)$|^[\d,]+$/.test(t)).length;
    expect(numbers(broken)).toBeGreaterThanOrEqual(numbers(spaced));
    const cut = (all: string[]) => all.filter((t) => t.includes("…")).length;
    expect(cut(broken)).toBeLessThanOrEqual(cut(spaced));
  });
});

describe("a dot label of two lines and its column's total", () => {
  it("do not read as one word", () => {
    const cfg: ChartConfig = {
      kind: "clustered",
      width: 480,
      height: 300,
      data: { categories: ["a", "b", "c"], series: [{ name: "Net\nsales", values: [120, 90, 60] }] },
      decorations: { barStyle: "dot", totals: true, segmentLabels: true, labelContent: ["series", "value"] },
    };
    const found = texts(buildChart(cfg).nodes).filter((n) => /^(label|total)-/.test(n.name ?? ""));
    const boxes = found.map(ink);
    for (const [i, a] of boxes.entries())
      for (const [k, b] of boxes.entries())
        if (i < k && found[i].name?.slice(0, 5) !== found[k].name?.slice(0, 5)) {
          const apartX = Math.max(b.x - (a.x + a.w), a.x - (b.x + b.w));
          const apartY = Math.max(b.y - (a.y + a.h), a.y - (b.y + b.h));
          expect(Math.max(apartX, apartY), `${found[i].name} by ${found[k].name}`).toBeGreaterThan(2);
        }
  });
});
