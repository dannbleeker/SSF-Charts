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
    // On every stage or on none.
    expect(
      said.filter((t) => /[a-z]/i.test(t)),
      said.join(" | "),
    ).toEqual([]);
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

  it.each([
    [480, 300, 12],
    [640, 360, 12],
    [960, 540, 18],
  ])("run through no label where the slice beside them points up at %ix%i", (width, height, fontSize) => {
    const nodes = nodesOf({
      kind: "pie",
      title: "Revenue by region",
      width,
      height,
      style: { fontSize },
      data: {
        categories: ["Nordics", "DACH", "UK & Ireland", "Benelux", "France", "South", "Rest of world", "Baltics"],
        series: [{ name: "Revenue", values: [34.2, 22.5, 14.8, 9.1, 7.3, 5.4, 3.2, 2.1] }],
      },
      pie: { breakout: [5, 6, 7] },
      decorations: { segmentLabels: true },
    });
    const labels = nodes.filter((n): n is TextNode => n.kind === "text" && /^label-\d/.test(n.name ?? ""));
    expect(labels.length).toBe(5);
    for (const t of labels)
      for (const l of lines(nodes, /^breakout-conn-/)) expect(lineMeetsBox(l, tightBox(t)), t.text).toBe(false);
  });
});

describe("the dashed lines past the slice next to Other", () => {
  it.each([
    [320, 200, 8, [5, 6, 7]],
    [480, 300, 10, [5, 6, 7]],
    [640, 360, 12, [6, 7]],
    [960, 540, 18, [5, 6, 7]],
  ])("break where its label stands at %ix%i", (width, height, fontSize, breakout) => {
    const nodes = nodesOf({
      kind: "pie",
      width,
      height,
      style: { fontSize },
      data: {
        categories: ["Danmark", "Sverige", "Norge", "Tyskland", "Holland", "Polen", "Storbritannien", "Øvrige"],
        series: [{ name: "Salg", values: [412.4, 231.8, 188.2, 122.5, 64.1, 41.9, 38.7, 22.3] }],
      },
      pie: { breakout },
      decorations: { segmentLabels: true },
    });
    const conns = lines(nodes, /^breakout-conn-/);
    const bar = Math.min(
      ...nodes.flatMap((n) => (/^breakout-seg-/.test(n.name ?? "") && n.kind === "rect" ? [n.x] : [])),
    );
    expect(conns.filter((l) => Math.abs(l.x2 - bar) < 0.01).length, "both reach the bar").toBe(2);
    for (const t of nodes.filter((n): n is TextNode => n.kind === "text" && /^label-\d/.test(n.name ?? "")))
      for (const l of conns) expect(lineMeetsBox(l, tightBox(t)), t.text).toBe(false);
  });
});

describe("a slice's label beside a pie's breakout bar", () => {
  it.each([
    [[6], 480, 300],
    [[2, 3], 400, 240],
    [[5, 6], 320, 200],
  ])("ends before the bar, its number kept (breakout %j)", (breakout, width, height) => {
    const nodes = nodesOf({
      kind: "pie",
      title: "Revenue by region",
      width,
      height,
      data: {
        categories: ["Nordics", "DACH", "UK & Ireland", "Benelux", "France", "Southern Europe", "Rest of world"],
        series: [{ name: "Revenue", values: [34.2, 22.5, 14.8, 9.1, 7.3, 5.4, 3.2] }],
      },
      pie: { breakout },
      decorations: { segmentLabels: true },
    });
    const bars = nodes.filter((n): n is RectNode => n.kind === "rect" && n.x > width * 0.6);
    expect(bars.length).toBe(breakout.length);
    const labels = nodes.filter((n): n is TextNode => n.kind === "text" && /^label-\d/.test(n.name ?? ""));
    expect(labels.length).toBe(7 - breakout.length);
    for (const t of labels) {
      expect(t.text).toMatch(/\d%$/);
      const b = tightBox(t);
      for (const r of bars)
        expect(b.x < r.x + r.w && b.x + b.w > r.x && b.y < r.y + r.h && b.y + b.h > r.y, t.text).toBe(false);
    }
  });
});

describe("a calendar of several years", () => {
  const calendar = (days: number, width = 640, height = 360) =>
    nodesOf({
      kind: "heatmap",
      width,
      height,
      heatmap: { calendar: true },
      data: {
        categories: Array.from({ length: days }, (_, i) =>
          new Date(Date.UTC(2023, 0, 1 + i)).toISOString().slice(0, 10),
        ),
        series: [{ name: "n", values: Array.from({ length: days }, (_, i) => (i * 7) % 13) }],
      },
    });
  const texts = (nodes: SceneNode[], re: RegExp) =>
    nodes.filter((n): n is TextNode => n.kind === "text" && re.test(n.name ?? ""));

  it.each([
    [300, 640, 360, 4],
    [1460, 640, 360, 2],
    [1500, 320, 200, 0],
  ])("prints no weekday on another (%i days at %ix%i)", (days, width, height, count) => {
    const names = texts(calendar(days, width, height), /^weekday-/);
    expect(names.length).toBe(count);
    for (let i = 1; i < names.length; i++) {
      const [a, b] = [names[i - 1], names[i]];
      expect(b.y + b.h / 2 - (a.y + a.h / 2)).toBeGreaterThan(a.fontSize);
    }
  });

  it("cuts no month at the right edge", () => {
    const cut = Array.from({ length: 60 }, (_, i) => 200 + i * 20).flatMap((d) =>
      texts(calendar(d, 320, 200), /^month-/).filter((t) => t.text.includes("…")),
    );
    expect(cut).toEqual([]);
  });

  it("says which year the months are in", () => {
    const names = texts(calendar(730), /^month-/).map((t) => t.text);
    expect(names.filter((t) => /\d/.test(t))).toEqual(["Jan 2023", "Jan 2024"]);
    expect(texts(calendar(300), /^month-/).some((t) => /\d/.test(t.text))).toBe(false);
  });
});

describe("a line's number", () => {
  it("does not run into the next one where the points stand close", () => {
    const a = Array.from({ length: 40 }, (_, i) => Math.round(50 + Math.abs(i - 20) * 8));
    const nodes = nodesOf({
      kind: "line",
      width: 640,
      height: 360,
      data: {
        categories: a.map((_, i) => `C${i}`),
        series: [
          { name: "a", values: a },
          { name: "b", values: a.map((v, i) => Math.round(v * 0.8 + (i % 3) * 5)) },
        ],
      },
      decorations: { segmentLabels: true },
    });
    const boxes = nodes
      .filter((n): n is TextNode => n.kind === "text" && /^label-\d+-/.test(n.name ?? ""))
      .map((t) => ({ t: t.text, ...tightBox(t) }));
    expect(boxes.length).toBe(80);
    const on = boxes.flatMap((p, i) =>
      boxes
        .slice(i + 1)
        .filter((q) => p.x < q.x + q.w && p.x + p.w > q.x && p.y < q.y + q.h && p.y + p.h > q.y)
        .map((q) => `${p.t} ${q.t}`),
    );
    expect(on).toEqual([]);
  });

  it("rises between the arms of a dip where another line stands under it", () => {
    const nodes = nodesOf({
      kind: "line",
      title: "Sales",
      width: 640,
      height: 360,
      data: {
        categories: ["Jun", "Jul", "Aug", "Sep", "Oct", "Nov"],
        series: [
          { name: "Nordics", values: [300, 470, 520, 410, 530, 560] },
          { name: "DACH", values: [340, 200, 350, 360, 310, 380] },
        ],
      },
      decorations: { segmentLabels: true },
    });
    const dip = nodes.find((n): n is TextNode => n.kind === "text" && n.text === "410")!;
    const ink = tightBox(dip);
    for (const l of lines(nodes, /^line-/)) expect(lineMeetsBox(l, ink), l.name).toBe(false);
  });

  it("steps to the side of its error bar that its own line does not cross", () => {
    const nodes = nodesOf({
      kind: "line",
      title: "Conversion rate with confidence",
      width: 320,
      height: 200,
      data: {
        categories: ["Q1 2025", "Q2 2025", "Q3 2025", "Q4 2025", "Q1 2026", "Q2 2026"],
        series: [
          { name: "Rate %", values: [2.1, 2.4, 2.2, 2.9, 3.1, 3.4] },
          { name: "Error", values: [0.3, 0.3, 0.4, 0.5, 0.4, 0.6] },
        ],
      },
      decorations: { segmentLabels: true, valueLines: [{ mode: "value", value: 2.5 }], valueAxis: true },
    });
    const first = tightBox(text(nodes, "label-0-0"));
    for (const l of lines(nodes, /^line-/)) expect(lineMeetsBox(l, first), l.name).toBe(false);
  });
});

describe("a scatter point's name", () => {
  it.each([undefined, 2])(
    "stands off the partition lines and the trend where there is room (degree: %s)",
    (trendDegree) => {
      const nodes = nodesOf({
        kind: "scatter",
        title: "Spend and revenue",
        width: 640,
        height: 400,
        data: {
          categories: ["Alpha", "Bravo", "Core", "Delta", "Echo", "Foxtrot"],
          series: [
            { name: "X", values: [12, 25, 40, 55, 62, 74] },
            { name: "Y", values: [18, 30, 38, 52, 55, 68] },
            { name: "Trend", values: [1, 1, 1, 1, 1, 1] },
            { name: "X line", values: [45] },
            { name: "Y line", values: [40] },
          ],
        },
        ...(trendDegree ? { scatter: { trendDegree } } : {}),
        decorations: { segmentLabels: true },
      });
      const names = nodes.filter((n): n is TextNode => n.kind === "text" && /^label-\d/.test(n.name ?? ""));
      expect(names.length).toBe(6);
      const across = lines(nodes, /^([xy]-line|trend)/);
      expect(across.length).toBeGreaterThan(2);
      for (const t of names) for (const l of across) expect(lineMeetsBox(l, tightBox(t)), t.text).toBe(false);
    },
  );
});

describe("a point label dodging the lines across a scatter", () => {
  const points = (width: number, height: number, fontSize: number, X: number[], Y: number[], more: object[]) =>
    nodesOf({
      kind: more.length > 1 ? "bubble" : "scatter",
      width,
      height,
      style: { fontSize },
      data: {
        categories: X.map((_, i) => `Point ${i + 1}`),
        series: [{ name: "X", values: X }, { name: "Y", values: Y }, ...more],
      },
      decorations: { segmentLabels: true },
    });

  it("costs the axis none of its numbers", () => {
    const X = [64, 50, 91, 5, 24, 17, 32, 14];
    const Y = [80, 98, 24, 37, 38, 40, 64, 93];
    const size = { name: "Size", values: [46, 52, 88, 0, 66, 93, 49, 47] };
    const ticks = (more: object[]) =>
      points(200, 120, 8, X, Y, more).filter((n) => n.kind === "text" && /^[xy]-axis$/.test(n.name ?? "") && n.text);
    expect(ticks([size, { name: "Trend", values: [1] }]).length).toBe(ticks([size, {}]).length);
  });

  it("gets the spot a neighbour with a choice had taken", () => {
    const names = [
      "Alfa",
      "Bravo",
      "Charlie",
      "Delta",
      "Echo",
      "Foxtrot",
      "Golf",
      "Hotel",
      "India",
      "Juliet",
      "Kilo",
      "Lima",
    ];
    const nodes = nodesOf({
      kind: "scatter",
      width: 640,
      style: { fontSize: 12 },
      height: 360,
      data: {
        categories: names,
        series: [
          { name: "X", values: [12, 25, 40, 55, 62, 74, 30, 48, 18, 66, 52, 36] },
          { name: "Y", values: [30, 55, 42, 70, 35, 60, 22, 50, 40, 64, 48, 38] },
        ],
      },
      decorations: { quadrants: { x: 45, y: 45 }, segmentLabels: true },
    });
    const labels = nodes.filter((n): n is TextNode => n.kind === "text" && names.includes(n.text));
    expect(labels.length).toBe(12);
    expect(lines(nodes, /^quadrant-[xy]$/).length).toBe(2);
    for (const t of labels)
      for (const l of lines(nodes, /^quadrant-[xy]$/)) expect(lineMeetsBox(l, tightBox(t)), t.text).toBe(false);
  });
});

describe("a sorted Marimekko", () => {
  it("puts its columns in the order of the widths it draws", () => {
    const nodes = nodesOf({
      kind: "mekko",
      width: 480,
      height: 300,
      categorySort: "descending",
      data: {
        categories: ["A", "B"],
        series: [
          { name: "one", values: [10, 4] },
          { name: "two", values: [-9, 0] },
        ],
      },
    });
    const at = (text: string) => nodes.find((n): n is TextNode => n.kind === "text" && n.text.startsWith(text))!.x;
    expect(at("A (")).toBeLessThan(at("B ("));
  });
});
