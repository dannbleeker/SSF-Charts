import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { CHART_KINDS, sampleConfig } from "../src/core/samples";
import type { LineNode, TextNode } from "../src/core/scene";
import type { ChartConfig, Decorations } from "../src/core/types";

/** A Marimekko draws no value axis either way up. The axis under a sideways plot was a copy of the upright one that knew no datamarks: the box in the pane did nothing there. */
const draw = (kind: ChartConfig["kind"], decor: Partial<Decorations>) => {
  const base = sampleConfig(kind);
  return buildChart({ ...base, horizontal: true, decorations: { ...base.decorations, ...decor } } as ChartConfig).nodes;
};
const rotating = CHART_KINDS.map((k) => k.kind).filter(
  (k) =>
    JSON.stringify(buildChart({ ...sampleConfig(k), horizontal: true })) !==
    JSON.stringify(buildChart(sampleConfig(k))),
);
const dashes = (nodes: ReturnType<typeof draw>) => nodes.filter((n) => n.name === "datamark") as LineNode[];
const numbers = (nodes: ReturnType<typeof draw>) =>
  nodes.filter((n): n is TextNode => n.kind === "text" && n.name === "value-axis");

describe("a datamark axis on a sideways chart", () => {
  for (const kind of rotating.filter((k) => k !== "mekko"))
    it(`${kind}: a dash over every number, on the chart`, () => {
      const nodes = draw(kind, { valueAxis: "datamarks" });
      const marks = dashes(nodes);
      const texts = numbers(nodes);
      expect(marks.length).toBeGreaterThan(1);
      expect(texts.length).toBe(marks.length);
      marks.forEach((m) => {
        expect(m.x1).toBe(m.x2);
        expect(m.y2).toBeGreaterThan(m.y1);
        expect(texts[0].y).toBeGreaterThanOrEqual(m.y2);
      });
      for (const t of texts) expect(t.y + t.fontSize * 1.21).toBeLessThanOrEqual(sampleConfig(kind).height);
      expect(dashes(draw(kind, { valueAxis: true }))).toEqual([]);
    });

  it("every kind that turns is asked", () => expect(rotating).toHaveLength(9));

  it("a Marimekko keeps no empty room for the axis it does not draw", () => {
    for (const horizontal of [false, true]) {
      const at = (valueAxis: Decorations["valueAxis"]) => {
        const base = sampleConfig("mekko");
        return buildChart({ ...base, horizontal, decorations: { ...base.decorations, valueAxis } }).nodes;
      };
      expect(at("datamarks")).toEqual(at(false));
      expect(at(true)).toEqual(at(false));
    }
  });

  it("can mark only the two ends of the scale", () => {
    const nodes = draw("clustered", { valueAxis: "datamarks", tickMode: "data" });
    expect(dashes(nodes)).toHaveLength(2);
    expect(numbers(nodes)).toHaveLength(2);
  });
});
