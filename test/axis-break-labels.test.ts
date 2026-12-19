import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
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
});
