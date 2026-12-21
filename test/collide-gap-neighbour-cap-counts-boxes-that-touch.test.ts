// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { resolveLabelCollisions, tightBox } from "../src/core/collide";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";
import type { SceneNode, TextNode } from "../src/core/scene";

/**
 * THE GAP SEARCH'S NEIGHBOUR BOUND COUNTS BOXES THAT TOUCH THE SEARCH AREA, not every box in the hash's cells.
 *
 * `climbIntoGap` gives up on a label with more than 64 settled neighbours. It counted every item the spatial hash
 * returned, which is every resident of the cells the search area touches (an item spanning several cells once per
 * cell), and the cells are as wide as the widest box, usually the title. A 20 x 3 stacked chart at the default
 * frame trips that, and its mean-line label lost the gap beside the title and was drawn over a total.
 */
const label = (over: Partial<TextNode>): TextNode => ({
  kind: "text",
  x: 100,
  y: 400,
  w: 40,
  h: 12,
  text: "a",
  fontSize: 10,
  color: "#000",
  align: "center",
  valign: "middle",
  ...over,
});

/** A column of fixed labels with ONE hole the 0.55 em climb steps over (y 350.2..362.5), and a total that must land in it. */
const gapCase = () => {
  const f = (y: number, k: number) => label({ y, h: 12.2, text: "f", name: `segment-label-0-${k}` });
  const fixed = [f(326, 0), f(338, 1), f(362.5, 2), f(387, 3)];
  const total = label({ y: 388, h: 12.2, text: "t", name: "total-0" });
  return { fixed, total };
};
const clear = (t: TextNode, os: TextNode[]) =>
  os.every((o) => t.y + t.h <= o.y + 1e-9 || t.y >= o.y + o.h - 1e-9 || t.x + t.w <= o.x || t.x >= o.x + o.w);

describe("the neighbour bound counts what touches the search area", () => {
  it("control: the hole is found", () => {
    const { fixed, total } = gapCase();
    resolveLabelCollisions([...fixed, total], 600);
    expect(clear(total, fixed)).toBe(true);
  });

  it("the hole is still found when 100 labels elsewhere share the hash's cells (a wide title sizes the cell)", () => {
    const { fixed, total } = gapCase();
    const title = label({
      x: 0,
      y: 5,
      w: 800,
      h: 14,
      text: "A long chart title".repeat(6),
      name: "title",
      align: "left",
    });
    const far: SceneNode[] = Array.from({ length: 100 }, (_, i) =>
      label({ x: 200 + (i % 20) * 15, y: 100 + Math.floor(i / 20) * 20, text: "f", name: "segment-label-9-" + i }),
    );
    resolveLabelCollisions([title, ...far, ...fixed, total], 600);
    expect(clear(total, fixed)).toBe(true);
  });

  it("a label with more than 64 boxes ON its search area still gives up, and leaves the hole unused", () => {
    const { fixed, total } = gapCase();
    // 70 fixed labels in the search area above the total (x 100..140, y 300..388), none of them in the hole's row.
    const crowd = Array.from({ length: 70 }, (_, i) =>
      label({ x: 100 + (i % 7) * 5, y: 300 + Math.floor(i / 7) * 3, h: 2, text: "c", name: "segment-label-8-" + i }),
    );
    const before = total.y;
    resolveLabelCollisions([...crowd, ...fixed, total], 600);
    expect(total.y).toBeLessThanOrEqual(before);
    expect(tightBox(total).h).toBeGreaterThan(0);
  });
});

const textOverlaps = (nodes: SceneNode[]): string[] => {
  const t = nodes.filter((n): n is TextNode => n.kind === "text" && !!n.text).map((n) => ({ n, b: tightBox(n) }));
  const hits: string[] = [];
  for (let i = 0; i < t.length; i++)
    for (let j = i + 1; j < t.length; j++) {
      const a = t[i].b;
      const b = t[j].b;
      if (a.x < b.x + b.w && a.x + a.w > b.x && a.y < b.y + b.h && a.y + a.h > b.y)
        hits.push(`${t[i].n.name} x ${t[j].n.name}`);
    }
  return hits;
};

describe("an ordinary dense stacked chart keeps its mean-line label in the gap beside the title", () => {
  it("20 categories x 3 series, segment labels, totals, CAGR and a mean line at 480x300: no two labels overlap", () => {
    const base = sampleConfig("stacked") as ChartConfig;
    const categories = Array.from({ length: 20 }, (_, i) => "Category " + i);
    const cfg = {
      ...base,
      width: 480,
      height: 300,
      title: "A reasonably long chart title for the test",
      decorations: {
        ...base.decorations,
        totals: true,
        cagr: { from: 0, to: 3 },
        segmentLabels: true,
        valueAxis: "datamarks",
        valueLines: [{ mode: "mean" }],
      },
      data: {
        ...base.data,
        categories,
        series: Array.from({ length: 3 }, (_, k) => ({ name: "Series " + k, values: categories.map(() => 50) })),
      },
    } as ChartConfig;
    expect(textOverlaps(buildChart(cfg).nodes)).toEqual([]);
  });
});
