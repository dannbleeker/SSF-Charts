import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { tightBox } from "../src/core/collide";
import { lineMeetsBox } from "../src/core/layout/line-labels";
import type { RectNode, SceneNode, TextNode } from "../src/core/scene";

// The axis-break band is a background-filled occluder over the cut. It was pushed
// AFTER the labels, so a value label centred inside the band (a bar that crosses
// the cut) was painted over and silently invisible.
const find = (nodes: SceneNode[], name: string) => nodes.find((n) => n.name === name);
const inBand = (lab: TextNode, band: RectNode) => lab.y + lab.h / 2 > band.y && lab.y + lab.h / 2 < band.y + band.h;

describe("an axis break does not hide the labels of the bars that cross it", () => {
  for (const kind of ["clustered", "stacked"] as const) {
    it(`${kind}: the band is drawn before every label and no label is centred in it`, () => {
      const sc = buildChart({
        kind,
        width: 480,
        height: 300,
        axisBreak: { from: 45, to: 55 },
        data: { categories: ["A", "B"], series: [{ name: "S", values: [30, 100] }] },
        decorations: { segmentLabels: true, categoryAxis: true, totals: true },
      } as never);
      const band = find(sc.nodes, "axis-break") as RectNode;
      const bandIdx = sc.nodes.indexOf(band);
      const texts = sc.nodes.filter((n) => n.kind === "text" && /^(label|total)-/.test(n.name ?? "")) as TextNode[];
      expect(texts.length).toBeGreaterThan(0);
      for (const t of texts) expect(sc.nodes.indexOf(t), t.name).toBeGreaterThan(bandIdx);
      const lab = find(sc.nodes, "label-0-1") as TextNode;
      expect(lab.text).toBe("100");
      expect(inBand(lab, band), "label '100' sits in the visible part of its bar").toBe(false);
      const bar = find(sc.nodes, "seg-0-1") as RectNode;
      expect(lab.y).toBeGreaterThanOrEqual(bar.y - 1);
      expect(lab.y + lab.h).toBeLessThanOrEqual(bar.y + bar.h + 1);
    });
  }

  it("waterfall: a bar crossing the break keeps a visible label, drawn after the band", () => {
    const sc = buildChart({
      kind: "waterfall",
      width: 480,
      height: 300,
      axisBreak: { from: 45, to: 55 },
      data: { categories: ["Start", "Up", "End"], series: [{ name: "S", values: [30, 70, 100] }] },
      waterfall: { totalIndices: [2] },
      decorations: { segmentLabels: true, categoryAxis: true },
    } as never);
    const band = find(sc.nodes, "axis-break") as RectNode;
    const bandIdx = sc.nodes.indexOf(band);
    const labels = sc.nodes.filter((n) => n.kind === "text" && /^label-/.test(n.name ?? "")) as TextNode[];
    expect(labels.length).toBeGreaterThan(0);
    for (const l of labels) {
      expect(sc.nodes.indexOf(l), l.name).toBeGreaterThan(bandIdx);
      expect(inBand(l, band), l.name).toBe(false);
    }
  });

  it("no label stands half in the band", () => {
    const { nodes } = buildChart({
      kind: "clustered",
      width: 480,
      height: 300,
      axisBreak: { from: 200, to: 600 },
      data: {
        categories: ["Nordjylland", "Midtjylland", "Syddanmark"],
        series: [
          { name: "2025", values: [820, 910, 860] },
          { name: "2026", values: [870, 980, 845] },
        ],
      },
      decorations: { segmentLabels: true },
    } as never);
    const band = find(nodes, "axis-break") as RectNode;
    const labels = nodes.filter((n): n is TextNode => n.kind === "text" && /^label-/.test(n.name ?? ""));
    expect(labels).toHaveLength(6);
    for (const l of labels) {
      const cy = l.y + l.h / 2;
      const half = l.fontSize * 0.4;
      expect(cy + half <= band.y || cy - half >= band.y + band.h, l.text).toBe(true);
    }
  });

  it("drops a label the bar has no height for beside the cut", () => {
    const { nodes } = buildChart({
      kind: "stacked",
      width: 480,
      height: 300,
      axisBreak: { from: 600, to: 900 },
      data: {
        categories: ["Nord\njylland", "Midt\njylland", "Syd\ndanmark"],
        series: [
          { name: "Løn", values: [500, 600, 550] },
          { name: "Drift", values: [300, 350, 320] },
        ],
      },
      decorations: { segmentLabels: true, labelContent: ["category", "value"] },
    } as never);
    const labels = nodes.filter((n): n is TextNode => n.kind === "text" && /^label-/.test(n.name ?? ""));
    // "Midt jylland 350" and "Syd danmark 320" have 16 points for two lines; the first column's 300 has room.
    expect(labels.map((l) => l.name)).toEqual(["label-0-0", "label-1-0", "label-0-1", "label-0-2"]);
  });

  /** A number's own height: its line box has air over and under it. */
  const inkOf = (t: TextNode) => {
    const box = tightBox(t);
    const air = (box.h - t.fontSize * 0.75) / 2;
    return { ...box, y: box.y + air, h: box.h - 2 * air };
  };

  it("no line of the cut runs through a column's total", () => {
    for (const kind of ["stacked", "clustered"]) {
      const { nodes } = buildChart({
        kind,
        width: 480,
        height: 300,
        axisBreak: { from: 200, to: 600 },
        data: {
          categories: ["A", "B", "C", "D"],
          series: [
            { name: "a", values: [150, 185, 120, 700] },
            { name: "b", values: [30, 8, 70, 15] },
          ],
        },
        decorations: { segmentLabels: true, totals: true },
      } as never);
      const totals = nodes.filter((n): n is TextNode => n.kind === "text" && /^total-/.test(n.name ?? ""));
      expect(totals).toHaveLength(4);
      for (const t of totals)
        for (const n of nodes)
          if (n.kind === "line" && /^axis-break-/.test(n.name ?? ""))
            expect(lineMeetsBox(n, inkOf(t)), `${kind} ${t.text}`).toBe(false);
    }
  });
});
