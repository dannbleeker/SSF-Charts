import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { tightBox, overlaps } from "../src/core/collide";
import { contrastRatio } from "../src/core/color";
import type { SceneNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

const draw = (cfg: object) => buildChart({ width: 480, height: 300, ...cfg } as unknown as ChartConfig).nodes;
const texts = (nodes: SceneNode[], name: RegExp) =>
  nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text && name.test(n.name ?? ""));
const rects = (nodes: SceneNode[], name: RegExp) =>
  nodes.flatMap((n) => (n.kind === "rect" && name.test(n.name ?? "") ? [n] : []));

const dark = { background: "#101820", text: "#ffffff", mutedText: "#c8c8c8" };
const NAMES = ["Alpha", "Bravo", "Charlie", "Delta", "Echo", "Foxtrot", "Golf", "Hotel", "India", "Juliet"];
const X = [26, 48, 28, 98, 23, 70, 64, 23, 75, 96];
const POINTS = [
  { name: "X", values: X },
  { name: "Y", values: [94, 58, 43, 18, 31, 43, 58, 23, 73, 71] },
];

it("the numbers of a waterfall's second axis stand beside the last bar, not on it", () => {
  const nodes = draw({
    kind: "combo",
    combo: { columns: "waterfall" },
    secondaryAxis: true,
    data: {
      categories: ["Start", "Q1", "End"],
      series: [
        { name: "Bridge", values: [100, 20, 120] },
        { name: "Margin", type: "line", values: [40, 42, 43] },
      ],
      totalIndices: [2],
    },
  });
  const numbers = texts(nodes, /^secondary-axis$/);
  expect(numbers.length).toBeGreaterThan(3);
  const bars = nodes.flatMap((n) => (n.kind === "rect" && n.w > 30 && n.h > 30 ? [n.x + n.w] : []));
  expect(Math.min(...numbers.map((n) => n.x))).toBeGreaterThanOrEqual(Math.max(...bars) - 1);
});

it("a label over a pale band on a dark slide is drawn in an ink that reads there", () => {
  const bands = [{ axis: "y", from: 40, to: 60, color: "#e8f0e4" }];
  const line = draw({
    kind: "line",
    style: dark,
    data: { categories: ["Q1", "Q2", "Q3", "Q4"], series: [{ name: "A", values: [30, 51, 48, 70] }] },
    decorations: { segmentLabels: true, bands },
  });
  const inks = new Map(line.flatMap((n) => (n.kind === "text" ? [[n.text, n.color]] : [])));
  for (const inside of ["51", "48"]) expect(contrastRatio(inks.get(inside)!, "#e8f0e4")).toBeGreaterThan(4);
  for (const outside of ["30", "70"]) expect(inks.get(outside)).toBe("#ffffff");
  const dots = draw({
    kind: "scatter",
    style: dark,
    data: { categories: NAMES, series: POINTS },
    decorations: { bands },
  });
  expect(contrastRatio(texts(dots, /^label-6$/)[0].color, "#e8f0e4")).toBeGreaterThan(4);
  // A number on a bar over the band keeps the bar's ink.
  const bar = (b: object[]) =>
    texts(
      draw({
        kind: "stacked",
        data: { categories: ["a"], series: [{ name: "A", values: [100] }] },
        decorations: { segmentLabels: true, bands: b },
      }),
      /^label|^seg-label/,
    ).map((n) => n.color);
  expect(bar([])).toHaveLength(1);
  expect(bar([{ axis: "y", from: 0, to: 100, color: "#ffffff" }])).toEqual(bar([]));
});

it("a red caption on a grey slide is drawn in the text's colour", () => {
  const caption = (background: string) =>
    texts(
      draw({
        kind: "scatter",
        style: { background, text: "#111111" },
        data: { categories: NAMES, series: [...POINTS, { name: "Trend", values: [1] }] },
      }),
      /^trend-stats$/,
    )[0]?.color;
  expect(caption("#8a8a8a")).toBe("#111111");
  expect(caption("#ffffff")).toBe("#e34948");
});

it("the size key and the points' names keep off the bars beside the plot", () => {
  const data = {
    categories: NAMES,
    series: [...POINTS, { name: "Size", values: [10, 20, 30, 40, 50, 60, 70, 80, 90, 15] }],
  };
  const bubble = draw({ kind: "bubble", data, decorations: { marginals: "x" } });
  const over = rects(bubble, /^marginal/);
  expect(over.length).toBeGreaterThan(2);
  const foot = Math.max(...over.map((r) => r.y + r.h));
  for (const n of texts(bubble, /^size-legend-label/)) expect(tightBox(n).y).toBeGreaterThanOrEqual(foot - 1);

  const both = draw({ kind: "scatter", data: { categories: NAMES, series: POINTS }, decorations: { marginals: "y" } });
  const names = texts(both, /^label-/);
  expect(names).toHaveLength(NAMES.length);
  expect(rects(both, /^marginal/).length).toBeGreaterThan(2);
  for (const r of rects(both, /^marginal/)) for (const n of names) expect(overlaps(tightBox(n), r)).toBe(false);
});

it("the groups' names beside a colour ramp get the rows they wrap to", () => {
  const nodes = draw({
    kind: "scatter",
    width: 300,
    height: 200,
    scatter: { markers: ["circle", "diamond"] },
    data: {
      categories: NAMES,
      series: [...POINTS, { name: "Color", values: X }, { name: "Group", values: [1, 2, 3, 1, 2, 3, 1, 2, 3, 1] }],
    },
  });
  const top = Math.min(...nodes.flatMap((n) => (n.kind === "line" && n.name?.startsWith("gridline") ? [n.y1] : [])));
  const group = nodes.filter((n): n is TextNode => n.kind === "text" && /^Group \d$/.test(n.text));
  expect(group).toHaveLength(3);
  for (const n of group) expect(tightBox(n).y + tightBox(n).h).toBeLessThanOrEqual(top + 1);
});

it("the second axis's numbers keep a gap to the last bar", () => {
  for (const n of [4, 5, 6, 7, 9]) {
    const categories = Array.from({ length: n }, (_, i) => `Q${i + 1}`);
    const row = (v: number, step: number) => categories.map((_, i) => v + i * step);
    const series = [
      { name: "A", values: row(10, 1) },
      { name: "L", values: row(50, 3), type: "line" },
    ];
    const nodes = draw({
      kind: "combo",
      combo: { columns: "stacked" },
      secondaryAxis: true,
      data: { categories, series },
    });
    const bars = Math.max(...rects(nodes, /^seg-/).map((r) => r.x + r.w));
    const numbers = texts(nodes, /^secondary-axis$/);
    expect(numbers.length).toBeGreaterThan(2);
    for (const t of numbers) expect(t.x, `${n} columns`).toBeGreaterThanOrEqual(bars + 2);
  }
});

it("a Mekko column with no width is no shape", () => {
  const series = [
    { name: "A", values: [15, 4] },
    { name: "B", values: [3, 6] },
  ];
  const data = { categories: ["a", "b"], series, xExtent: [null, 8] };
  const segments = rects(draw({ kind: "mekko", data }), /^seg-/);
  expect(segments).toHaveLength(2);
  for (const r of segments) expect(r.w).toBeGreaterThan(100);
});

it("a word half on a band and a target mark on one read there too", () => {
  const PALE = "#e8f0e4";
  const names = texts(
    draw({
      kind: "scatter",
      width: 300,
      height: 200,
      style: dark,
      data: { categories: NAMES, series: POINTS },
      decorations: { bands: [{ axis: "x", from: 36, to: 60, color: PALE }] },
    }),
    /^label-/,
  );
  const half = names.find((n) => n.text === "Charlie")!;
  for (const ground of [PALE, dark.background])
    expect(contrastRatio(half.color, ground), ground).toBeGreaterThanOrEqual(2);
  expect(names.find((n) => n.text === "Echo")!.color).toBe(dark.text);

  const lines = draw({
    kind: "clustered",
    style: dark,
    data: {
      categories: ["a", "b"],
      series: [
        { name: "A", values: [42, 48] },
        { name: "Target", values: [50, 52] },
      ],
    },
    decorations: { bands: [{ axis: "y", from: 0, to: 60, color: PALE }], valueLines: [{ mode: "mean" }] },
  }).flatMap((n) => (n.kind === "line" && /^(target|value-line)-\d+$/.test(n.name ?? "") ? [n.stroke] : []));
  expect(lines).toHaveLength(3);
  for (const stroke of lines) expect(contrastRatio(stroke, PALE)).toBeGreaterThanOrEqual(2);
});

it("a combo's number at a dip stands under its point, clear of the line's two arms", () => {
  const dip = (low: number, column: number) => {
    const nodes = draw({
      kind: "combo",
      combo: { columns: "stacked" },
      numberFormat: { decimals: 0, locale: "da-DK" },
      data: {
        categories: ["2021", "2022", "2023", "2024", "2025"],
        series: [
          { name: "Nord", values: [column, column, column, column, column] },
          { name: "Resultat", type: "line", values: [4000000, 4200000, low, 4400000, 4300000] },
        ],
      },
      decorations: { segmentLabels: true },
    });
    const label = texts(nodes, /^combo-label-0-2$/)[0];
    const marker = rects(nodes, /^combo-marker-0-2$/)[0];
    return { ink: tightBox(label), mark: marker.y + marker.h / 2 };
  };
  const roomy = dip(3800000, 3000000);
  expect(roomy.ink.y).toBeGreaterThan(roomy.mark);
  // Over a column there is no room under the point: it stays where it was.
  const tight = dip(3800000, 3700000);
  expect(tight.ink.y).toBeLessThan(tight.mark);
});

it("a cascade's dropped number is set smaller, or loses its share, and is never cut", () => {
  const box = (width: number) =>
    texts(
      draw({
        kind: "cascade",
        width,
        numberFormat: { decimals: 0, locale: "da-DK", suffix: " mio. kr." },
        data: {
          categories: ["Total", "Answered | Dropped", "With a case | Without a case"],
          series: [{ name: "N", values: [4986, 4616, 3405] }],
        },
      }),
      /^drop-value-2$/,
    )[0];
  for (const width of [360, 300]) expect(box(width).text).toMatch(/^1\.211 mio\. kr\. \(26,2\s%\)$/);
  expect(box(300).fontSize).toBeLessThan(box(480).fontSize);
});

it("a name printed with its scenario gets the room for it", () => {
  for (const kind of ["line", "stacked"]) {
    const series = [
      { name: "Omsætning", scenario: "FC", values: [1, 2, 3] },
      { name: "B", values: [2, 3, 5] },
    ];
    const names = texts(draw({ kind, data: { categories: ["a", "b", "c"], series } }), /^series-label/);
    expect(names.map((n) => n.text)).toContain("Omsætning (FC)");
    for (const n of names) expect(n.fontSize, kind).toBe(10);
  }
});

it("a cascade of many narrow stages prints every stage's number whole", () => {
  const values = Array.from({ length: 12 }, (_, i) => Math.round(120000 * 0.8 ** i));
  const nodes = draw({
    kind: "cascade",
    data: { categories: values.map((_, i) => `Stage ${i + 1}`), series: [{ name: "N", values }] },
    decorations: { segmentLabels: true, categoryAxis: true },
  });
  const said = texts(nodes, /^stage-label-/).map((n) => n.text);
  for (const v of values)
    expect(
      said.some((x) => x.includes(v.toLocaleString("en-US"))),
      String(v),
    ).toBe(true);
  expect(said.filter((x) => /\(.*…/.test(x))).toEqual([]);
});

it("a Mekko's empty column does not set the size of the other names, and a scenario gets its room", () => {
  const nodes = draw({
    kind: "mekko",
    data: {
      categories: ["North", "Zero", "South", "East"],
      series: [
        { name: "Revenue", scenario: "AC", values: [10, 0, 30, 5] },
        { name: "Cost", scenario: "AC", values: [20, 0, 10, 15] },
      ],
    },
    decorations: { seriesLabels: true, categoryAxis: true },
  });
  const sizes = texts(nodes, /^(category|series-label)-/).map((n) => n.fontSize);
  expect(sizes.length).toBeGreaterThan(4);
  expect(new Set(sizes)).toEqual(new Set([10]));
});

const combo = (columns: string, names: string[], o: object = {}) =>
  draw({
    kind: "combo",
    combo: { columns },
    data: {
      categories: ["Q1", "Q2", "Q3", "Q4"],
      series: [
        ...names
          .slice(0, -1)
          .map((name, i) => ({ name, scenario: "AC", values: [30, 40, 20, 35].map((v) => v / (i + 1)) })),
        { name: names[names.length - 1], scenario: "PL", type: "line", values: [70, 85, 52, 80] },
      ],
    },
    decorations: { seriesLabels: true, segmentLabels: true },
    ...o,
  });

it.each([
  ["stacked", {}],
  ["stacked", { secondaryAxis: true }],
  ["clustered", {}],
  ["mekko", {}],
  ["area", {}],
  ["waterfall", {}],
])("the longest name beside a combo is its line's, and all are whole at the chart's size: %s %o", (columns, o) => {
  const names = columns === "waterfall" ? ["Bridge", "Operating margin"] : ["Sales", "Cost", "Operating margin"];
  const said = texts(combo(columns, names, o), /series-label/);
  expect(said.map((n) => n.text)).toContain("Operating margin (PL)");
  expect(new Set(said.map((n) => n.fontSize))).toEqual(new Set([10]));
});

it("a line's name beside a waterfall stands clear of the last bar", () => {
  const nodes = combo("waterfall", ["Bridge", "Operating margin"]);
  const [name] = texts(nodes, /^combo-series-label/);
  for (const bar of rects(nodes, /^bar-/)) expect(overlaps(tightBox(name), bar), bar.name).toBe(false);
});

it("a cascade's lost numbers keep their unit", () => {
  const nodes = draw({
    kind: "cascade",
    width: 420,
    numberFormat: { decimals: 0, locale: "da-DK", suffix: " mio. kr." },
    data: {
      categories: ["Leads", "Qualified", "Proposal", "Negotiation", "Won", "Retained"],
      series: [{ name: "v", values: [12345, 8421, 5210, 3180, 2290, 1610] }],
    },
    decorations: { segmentLabels: true },
  });
  const said = texts(nodes, /^drop-value-/).map((n) => n.text);
  expect(said.length).toBeGreaterThan(2);
  expect(said.filter((x) => !x.includes("mio. kr."))).toEqual([]);
});

it("the arrows read over a pale band on a dark slide", () => {
  const band = "#e8f0e4";
  const nodes = draw({
    kind: "stacked",
    style: dark,
    data: {
      categories: ["A", "B", "C", "D"],
      series: [{ name: "a", values: [100, 110, 120, 150] }],
    },
    decorations: {
      cagr: { from: 0, to: 3 },
      difference: { from: 0, to: 3 },
      bands: [{ axis: "y", from: 0, to: 1000, color: band }],
    },
  });
  const inks = nodes.flatMap((n) =>
    n.kind === "line" && /^(cagr-line|diff-line|diff-level.*)$/.test(n.name ?? "")
      ? [n.stroke]
      : n.kind === "arrowhead" && /^diff-head$/.test(n.name ?? "")
        ? [n.fill]
        : [],
  );
  expect(inks.length).toBe(4);
  for (const ink of inks) expect(contrastRatio(ink, band), ink).toBeGreaterThanOrEqual(2);
});

it("a segment's number leaves the dotted level of the difference arrow when one point of air is all there is", () => {
  const nodes = draw({
    kind: "stacked",
    title: "Decorations",
    data: {
      categories: ["2022", "2023", "2024", "2025"],
      series: [
        { name: "Enterprise", values: [34, 40, 47, 56] },
        { name: "SMB", values: [22, 26, 31, 35] },
        { name: "Consumer", values: [18, 17, 19, 22] },
      ],
    },
    decorations: {
      totals: true,
      segmentLabels: true,
      seriesLabels: true,
      difference: { from: 0, to: 3 },
      cagr: { from: 0, to: 3 },
    },
  });
  const level = nodes.find((n) => n.name === "diff-level");
  if (level?.kind !== "line") throw new Error("no level");
  for (const t of texts(nodes, /^label-/)) {
    const b = tightBox(t);
    expect(level.y1 > b.y && level.y1 < b.y + b.h, t.text).toBe(false);
  }
});

it("a cascade's shares are set for the widest one it prints", () => {
  for (const width of [250, 262]) {
    const nodes = draw({
      kind: "cascade",
      width,
      data: { categories: ["A", "B", "C", "D", "E"], series: [{ name: "N", values: [1000, 1000, 900, 800, 700] }] },
      decorations: { segmentLabels: true, categoryAxis: true },
    });
    const said = texts(nodes, /^stage-label-\d-2$/);
    expect(said.map((n) => n.text)).toContain("(100.0%)");
    expect(said).toHaveLength(4);
  }
});

it.each(["stacked", "clustered", "waterfall", "mekko", "line", "combo"])(
  "a segment's own label names the series with its scenario: %s",
  (kind) => {
    const series = [
      { name: "Sales", scenario: "AC", values: [40, 30] },
      { name: "Cost", scenario: "PL", values: [35, 25] },
    ].slice(0, kind === "waterfall" ? 1 : 2);
    const nodes = draw({
      kind,
      width: 900,
      height: 500,
      data: { categories: ["A", "B"], series },
      decorations: { segmentLabels: true, labelContent: ["series", "value"] },
    });
    const said = texts(nodes, /./).map((n) => n.text);
    expect(said.filter((x) => x.includes("Sales")).length).toBeGreaterThan(0);
    for (const x of said.filter((x) => x.includes("Sales"))) expect(x).toContain("Sales (AC)");
  },
);

it("a total bar's grey is seen on a grey slide, and a grey the chart names is kept", () => {
  const total = (style: object) =>
    rects(
      draw({
        kind: "waterfall",
        style,
        data: { categories: ["A", "B", "End"], series: [{ name: "Bridge", values: [40, 20, 0] }] },
        waterfall: { totalIndices: [2] },
      }),
      /./,
    ).map((r) => r.fill as string);
  const seen = total({ background: "#808080" });
  expect(seen.length).toBeGreaterThan(2);
  expect(contrastRatio(seen[seen.length - 1], "#808080")).toBeGreaterThan(1.3);
  expect(total({})).toContain("#898781");
  expect(total({ background: "#808080", neutral: "#7f7f7f" })).toContain("#7f7f7f");
});

it("on a mid-grey slide the lines that cross onto a band read on the slide and on the band", () => {
  const data = {
    categories: ["2022", "2023", "2024", "2025"],
    series: [
      { name: "A", values: [34, 40, 47, 56] },
      { name: "B", values: [22, 26, 31, 35] },
    ],
  };
  const grey = { background: "#808080", mutedText: "#1f1f1f", axis: "#333333", gridline: "#a6a6a6" };
  for (const [text, color] of [
    ["#000000", "#222222"],
    ["#ffffff", "#efeee8"],
  ]) {
    const nodes = draw({
      kind: "stacked",
      data,
      style: { ...grey, text },
      decorations: { difference: { from: 0, to: 3 }, bands: [{ axis: "y", from: 20, to: 60, color }] },
    });
    const line = nodes.find((n) => n.kind === "line" && n.name === "diff-line");
    if (line?.kind !== "line") throw new Error("no difference arrow");
    for (const ground of ["#808080", color]) expect(contrastRatio(line.stroke, ground), ground).toBeGreaterThan(2);
  }
});
