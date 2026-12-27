import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { tightBox } from "../src/core/collide";
import type { ChartConfig } from "../src/core/types";
import type { TextNode } from "../src/core/scene";

const mk = (kind: string, values: number[], vl: object, title?: string): ChartConfig =>
  ({
    kind,
    width: 480,
    height: 300,
    title,
    data: { categories: ["A", "B", "C"], series: [{ name: "S", values }] },
    decorations: { valueLines: [vl], valueAxis: true, categoryAxis: true, segmentLabels: true },
  }) as unknown as ChartConfig;

const label = (cfg: ChartConfig) => {
  const sc = buildChart(cfg);
  const l = sc.nodes.find((n) => n.name === "value-line-label-0") as TextNode;
  const line = sc.nodes.find((n) => n.name === "value-line-0") as { y1: number };
  const title = sc.nodes.find((n) => n.name === "title") as TextNode | undefined;
  return { l, line, titleBottom: title ? tightBox(title).y + tightBox(title).h : 0 };
};

describe("a value line's label stays inside the chart and clear of the title", () => {
  for (const kind of ["clustered", "stacked", "line"]) {
    for (const title of [undefined, "A title"]) {
      it(`${kind}${title ? " titled" : ""}: a line at the axis maximum`, () => {
        const { l, titleBottom } = label(mk(kind, [60, 80, 100], { value: 100 }, title));
        expect(l, "label drawn").toBeTruthy();
        expect(tightBox(l).y).toBeGreaterThanOrEqual(titleBottom - 0.5);
      });
      it(`${kind}${title ? " titled" : ""}: a mean line within 1% of the axis maximum`, () => {
        const { l, titleBottom } = label(mk(kind, [100, 100, 99], { mode: "mean" }, title));
        expect(l, "label drawn").toBeTruthy();
        expect(tightBox(l).y).toBeGreaterThanOrEqual(titleBottom - 0.5);
      });
    }
  }
  it("a line with room above keeps its label above", () => {
    const { l, line } = label(mk("clustered", [60, 80, 100], { value: 40 }));
    expect(tightBox(l).y + tightBox(l).h).toBeLessThanOrEqual(line.y1 + 0.5);
  });
});

it("a chart with nothing to average has no mean line", () => {
  const combo = (type: string) =>
    buildChart({
      kind: "combo",
      width: 480,
      height: 300,
      data: {
        categories: ["A", "B"],
        series: [
          { name: "L", type: "line", values: [100, 200] },
          { name: "M", type, values: [150, 160] },
        ],
      },
      decorations: { valueLines: [{ mode: "mean" }, { mode: "value", value: 120 }] },
    } as unknown as ChartConfig).nodes.flatMap((n) =>
      n.kind === "text" && /^value-line-label/.test(n.name ?? "") ? [n.text] : [],
    );
  expect(combo("line")).toEqual(["120"]);
  expect(combo("column")).toEqual(["Ø 155", "120"]);
});
