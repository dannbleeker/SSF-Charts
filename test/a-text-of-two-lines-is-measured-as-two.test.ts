import { describe, expect, it } from "vitest";
import { buildAgendaScene } from "../src/core/agenda";
import { buildChart } from "../src/core/chart";
import { overlaps, tightBox } from "../src/core/collide";
import { buildKpiTile, buildProcessFlow, buildTableScene } from "../src/core/elements";
import { sampleConfig } from "../src/core/samples";
import { labelLines, type Scene, type TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/**
 * Several places worked out a text's height as one line: the collision passes, so that a growth caption settled on the second line
 * of a title; the panel grid's footnote; a table's rows.
 */
const texts = (scene: Scene) => scene.nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text);
const struck = (scene: Scene) => {
  const all = texts(scene).map((n) => ({ n, box: tightBox(n) }));
  return all.flatMap((a, i) =>
    all
      .slice(i + 1)
      .filter((b) => overlaps(a.box, b.box))
      .map((b) => `${a.n.name} over ${b.n.name}`),
  );
};

describe("tightBox", () => {
  const node = (over: Partial<TextNode>): TextNode =>
    ({
      kind: "text",
      x: 0,
      y: 100,
      w: 90,
      h: 15,
      fontSize: 10,
      color: "#000",
      align: "left",
      text: "a\nb",
      ...over,
    }) as TextNode;
  it("holds every line, on the side the text grows to", () => {
    expect(tightBox(node({ valign: "top" }))).toMatchObject({ y: 100, h: 24.5 });
    expect(tightBox(node({ valign: "bottom" }))).toMatchObject({ y: 90.5, h: 24.5 });
    expect(tightBox(node({ valign: "middle" }))).toMatchObject({ y: 95.25, h: 24.5 });
    expect(tightBox(node({ valign: "top", text: "a" })).h).toBe(12.5);
  });
});

it("a growth caption stays off every line of the title", () => {
  let captions = 0;
  for (const kind of ["stacked", "line", "area", "combo", "waterfall"] as const)
    for (const [width, height] of [
      [160, 130],
      [160, 100],
      [200, 100],
      [160, 150],
    ])
      for (const title of ["Revenue by region\nin thousands", "Revenue\nby region\nin thousands"]) {
        const sample = sampleConfig(kind);
        const cfg = { ...sample, width, height, title, valueAxisTitle: "EUR k" } as ChartConfig;
        cfg.decorations = { ...sample.decorations, cagr: { from: 0, to: 1 }, valueAxis: true };
        const scene = buildChart(cfg);
        captions += texts(scene).filter((n) => n.name === "cagr-label").length;
        expect(
          struck(scene).filter((s) => /title/.test(s) && /cagr/.test(s)),
          `${kind} ${width}x${height}`,
        ).toEqual([]);
      }
  expect(captions).toBeGreaterThan(5);
});

it.each(["stacked", "clustered", "line", "area"] as const)(
  "small multiples of %s keep a footnote's lines clear",
  (kind) => {
    const cfg = {
      ...sampleConfig(kind),
      width: 480,
      height: 300,
      multiples: { columns: 2 },
      footnote: "Source: Finance\nNote",
    };
    const scene = buildChart(cfg as ChartConfig);
    expect(texts(scene).some((n) => n.name === "footnote")).toBe(true);
    expect(struck(scene).filter((s) => /footnote/.test(s))).toEqual([]);
  },
);

it.each(["stacked", "clustered"] as const)("panels of %s are equally high when one is named on two lines", (kind) => {
  const values = [5, 10, 20];
  const cfg: ChartConfig = {
    kind,
    width: 600,
    height: 400,
    multiples: { columns: 2 },
    data: { categories: ["a", "b", "c"], series: ["A", "B\nsecond", "C", "D"].map((name) => ({ name, values })) },
  };
  const bars = buildChart(cfg).nodes.flatMap((n) => (n.kind === "rect" && /^p\d.*seg/.test(n.name ?? "") ? [n.h] : []));
  expect(bars.length).toBe(12);
  expect(new Set(bars.map((h) => h.toFixed(3))).size).toBe(3);
});

describe("elements", () => {
  it.each(["rules", "grid"] as const)("a table's row holds a cell of three lines (%s)", (style) => {
    const cells = [
      ["Region\nname", "Q1"],
      ["North\nand west\nand more", "10"],
      ["South", "11"],
    ];
    const scene = buildTableScene(cells, 300, { style });
    expect(struck(scene)).toEqual([]);
    expect(Math.max(...texts(scene).map((n) => tightBox(n).y + tightBox(n).h))).toBeLessThanOrEqual(scene.height);
    expect(buildTableScene(cells, 300, { style, maxHeight: 70 }).height).toBeLessThanOrEqual(70.02);
  });
  it("a KPI tile has one line for each of its texts, and a flow's label stays in its chevron", () => {
    expect(struck(buildKpiTile({ label: "Net\nrevenue", value: "4\n200", delta: "+3%\nvs LY" }))).toEqual([]);
    const flow = texts(buildProcessFlow(["Plan\nand\nagree", "Do"]));
    for (const n of flow) expect(tightBox(n).h).toBeLessThanOrEqual(40);
  });
  it("an agenda has one line for its title and for each chapter", () => {
    const two = Array.from({ length: 16 }, (_, i) => `Chapter ${i + 1}\vand more\nof it`);
    const scene = buildAgendaScene(two, { title: "Strategy\nand direction", highlight: 2 });
    expect(texts(scene).filter((n) => labelLines(n.text).length > 1)).toEqual([]);
    expect(struck(scene)).toEqual([]);
  });
  it("a blank line in a one-line text leaves no spare space", () => {
    const scene = buildAgendaScene(["\nIntro", "Plan\n\nBudget"], { title: " \nAgenda" });
    const drawn = texts(scene).map((n) => n.text);
    for (const text of ["Agenda", "Intro", "Plan Budget"]) expect(drawn).toContain(text);
    expect(texts(buildKpiTile({ label: "L", value: "\n42\n\n7" })).map((n) => n.text)).toContain("42 7");
  });
  it("a KPI tile whose label is only space has none", () => {
    for (const label of [" ", "\n"])
      expect(buildKpiTile({ label, value: "5" })).toEqual(buildKpiTile({ label: "", value: "5" }));
  });
  it("a table takes a style out of JSON as a chart does", () => {
    const scene = buildTableScene([["a"], ["b"]], 200, { chartStyle: { text: {} } as never });
    for (const n of texts(scene)) expect(typeof n.color).toBe("string");
  });
});

it("a calendar with no empty day drawn has no key for one", () => {
  const key = (values: (number | null)[]) =>
    buildChart({
      kind: "heatmap",
      width: 480,
      height: 300,
      heatmap: { calendar: true },
      data: { categories: ["2024-01-01", "2024-01-01", "2024-01-02", "2024-01-09"], series: [{ name: "S", values }] },
    } as ChartConfig).nodes.some((n) => n.name === "legend-nodata");
  expect(key([null, 5, 3, 1])).toBe(false);
  expect(key([4, 5, null, 1])).toBe(true);
});
