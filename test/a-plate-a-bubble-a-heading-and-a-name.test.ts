import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { overlaps, tightBox } from "../src/core/collide";
import { textWidth } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import type { LineNode, RectNode, SceneNode, TextNode } from "../src/core/scene";
import { groupSlideShapes } from "../src/render/ooxml";
import { parseClipboardGrid } from "../src/taskpane/clipboard-grid";

const build = (cfg: unknown) => buildChart(cfg as ChartConfig).nodes;
const named = <T extends SceneNode>(nodes: SceneNode[], re: RegExp) =>
  nodes.filter((n) => re.test(n.name ?? "")) as T[];

it.each([
  ["Sales, net, USD\n1,234,567\n2,345,678\n", 1],
  ["Cost (DKK, excl. VAT)\n1,200\n2,300\n", 1],
  ["Omsætning, mio. kr.\n12,5\n13,1\n", 1],
  ["Omsætning, t.kr.\n12,5\n13,7\n", 1],
  ["Omsætning, pct.\n12,5\n13,7\n", 1],
  ["Omsætning, 1.000 kr.\n12,5\n13,7\n", 1],
  ["Omsætning, $m\n12,5\n13,7\n", 1],
  ["Omsætning, DKKm\n12,5\n13,7\n", 1],
  ["Omsætning, MDKK\n12,5\n13,7\n", 1],
  ["Omsætning, percent\n12,5\n13,7\n", 1],
  ["Omsætning, tonnes\n12,5\n13,7\n", 1],
  ["Omsætning, days\n12,5\n13,7\n", 1],
  ["Omsætning, hours\n12,5\n13,7\n", 1],
  ["Omsætning, units\n12,5\n13,7\n", 1],
  ["Omsætning, MWh\n12,5\n13,7\n", 1],
  ["Month, Sales\n1,150\n2,200\n", 2],
  ["Region, Total\n1,150\n2,200\n", 2],
  ["x, y\n1,2\n3,4\n", 2],
  ["Height, Weight\n170,65\n180,80\n", 2],
])("reads %j as %i column(s)", (text, columns) => {
  const grid = parseClipboardGrid(text);
  expect(grid.map((r) => r.length)).toEqual(grid.map(() => columns));
});

it("reads a long run of brackets quickly", () => {
  const from = Date.now();
  parseClipboardGrid(`${"(".repeat(100_000)}),b\n1,2`);
  expect(Date.now() - from).toBeLessThan(2000);
});

it("gives a band's name a box no narrower than the name", () => {
  const nodes = build({
    kind: "clustered",
    width: 480,
    height: 300,
    data: {
      categories: ["Y19", "Y20", "Y21", "Y22", "Y23", "Y24", "Y25"],
      series: [{ name: "S", values: [95, 40, 83, 42, 58, 82, 41] }],
    },
    decorations: {
      valueAxis: true,
      segmentLabels: false,
      valueLines: [{ mode: "value", value: 94 }],
      bands: [{ axis: "x", from: 1, to: 1, label: "Forecast period" }],
    },
  });
  const name = named<TextNode>(nodes, /^band-label-0$/)[0];
  expect(name.w).toBeGreaterThanOrEqual(textWidth(name.text, name.fontSize));
  const number = named<TextNode>(nodes, /^value-line-label-0$/)[0];
  expect(overlaps(tightBox(name), tightBox(number))).toBe(false);
});

describe("the second turn of the callouts", () => {
  it("leaves a bubble whose tail only grazes a number's line spacing", () => {
    const nodes = build({
      kind: "line",
      width: 480,
      height: 300,
      title: "Gross margin",
      data: {
        categories: ["2022", "2023", "2024", "2025", "2026", "2027", "2028"],
        series: [
          { name: "Core", values: [46, 83, 42, 58, 82, 41, 72] },
          { name: "APAC", values: [84, 73, 83, 35, 26, 66, 77] },
          { name: "East", values: [52, 62, 43, 53, 22, 53, 54] },
        ],
      },
      decorations: {
        valueAxis: true,
        segmentLabels: false,
        valueLines: [{ mode: "value", value: 45 }],
        callouts: [
          { text: "New contract signed", category: 1 },
          { text: "Price change", category: 0 },
        ],
        bands: [{ axis: "x", from: 2, to: 2, label: "Forecast period" }],
      },
      multiples: { columns: 2 },
    });
    const boxes = named<RectNode>(nodes, /callout-box-1$/);
    const names = named<TextNode>(nodes, /band-label-0$/);
    expect(boxes.length).toBeGreaterThan(0);
    for (const b of boxes)
      for (const n of names) expect(overlaps(b, { ...n, w: textWidth(n.text, n.fontSize) })).toBe(false);
  });
});

it("draws no difference arrow of no length", () => {
  const nodes = build({
    kind: "line",
    width: 620,
    height: 420,
    data: {
      categories: ["2024", "2025", "2026", "2027", "2028"],
      series: [{ name: "Sales", values: [23, 90, 30, 60, 23] }],
    },
    decorations: { sparkline: true, difference: { from: 0, to: 4 } },
  });
  expect(named<LineNode>(nodes, /^diff-line$/)).toEqual([]);
  expect(named<TextNode>(nodes, /^diff-label$/)).toHaveLength(1);
});

it("writes the chart's title beside its description on a generated group", () => {
  const sp = (id: number) =>
    `<p:sp><p:nvSpPr><p:cNvPr id="${id}" name="s"/></p:nvSpPr><p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="9" cy="9"/></a:xfrm></p:spPr></p:sp>`;
  const xml = `<p:spTree><p:nvGrpSpPr/><p:grpSpPr></p:grpSpPr>${sp(2)}${sp(3)}</p:spTree>`;
  expect(groupSlideShapes(xml, undefined, "A chart", "Sales & costs")).toContain(
    'descr="A chart" title="Sales &amp; costs"',
  );
});
