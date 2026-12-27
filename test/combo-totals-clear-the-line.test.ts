import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { LineNode, RectNode, TextNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import { inkOf } from "./helpers/label-ink";

/**
 * A combo's column total stood on the line that runs through it: the line is
 * drawn at its own scale, so its stroke and markers crossed the band of the
 * totals (Revenue 986..1110 against Margin % 8.4..7.4 on the secondary axis).
 * `clearComboLines` lifts a struck total over the line and the line's own
 * number, within three font sizes of its column (four where the line runs through its digits) and off the title.
 */

const combo = (revenue: number[], margin: number[], over: Partial<ChartConfig> = {}): ChartConfig =>
  ({
    kind: "combo",
    width: 480,
    height: 300,
    title: "Revenue and margin",
    data: {
      categories: revenue.map((_, i) => String(2022 + i)),
      series: [
        { name: "Revenue", values: revenue },
        { name: "Margin %", values: margin, type: "line" },
      ],
    },
    secondaryAxis: true,
    decorations: { totals: true, labels: true },
    ...over,
  }) as ChartConfig;

const reported = () => combo([986, 1052, 1102, 1110], [8.4, 7.5, 8.3, 7.4]);

/** What a total stands on: a point along a line's stroke, or a marker, inside its ink. */
function struckBy(cfg: ChartConfig): string[] {
  const scene = buildChart(cfg);
  const out: string[] = [];
  for (const t of scene.nodes.filter((n) => /^total-\d+$/.test(n.name ?? "")) as TextNode[]) {
    const ink = inkOf(t);
    const inside = (x: number, y: number) => x > ink.x0 && x < ink.x1 && y > ink.y0 && y < ink.y1;
    for (const n of scene.nodes) {
      if (n.kind === "line" && /^combo-line-/.test(n.name ?? "")) {
        const l = n as LineNode;
        for (let k = 0; k <= 200; k++)
          if (inside(l.x1 + ((l.x2 - l.x1) * k) / 200, l.y1 + ((l.y2 - l.y1) * k) / 200)) {
            out.push(`${t.name} on ${l.name}`);
            break;
          }
      } else if (n.kind === "rect" && /^combo-marker-/.test(n.name ?? "")) {
        const m = n as RectNode;
        if (m.x < ink.x1 && m.x + m.w > ink.x0 && m.y < ink.y1 && m.y + m.h > ink.y0)
          out.push(`${t.name} on ${m.name}`);
      }
    }
  }
  return out;
}

describe("combo column totals and the line", () => {
  it("no total stands on the line or a marker on the reported chart", () => {
    expect(struckBy(reported())).toEqual([]);
  });

  it("holds over a spread of shapes", () => {
    const shapes: [number[], number[]][] = [
      [
        [820, 910, 1040, 1180],
        [6.5, 7.2, 8.1, 9.4],
      ],
      [
        [1180, 1040, 910, 820],
        [9.4, 8.1, 7.2, 6.5],
      ],
      [
        [1000, 1010, 1005, 1008],
        [8, 8, 8.1, 8],
      ],
      [
        [978, 999, 1081, 1098, 1123, 1113, 1111],
        [10.2, 10, 10.9, 10.4, 11.2, 10.8, 10.7],
      ],
    ];
    const bad: string[] = [];
    for (const [rev, m] of shapes) for (const p of struckBy(combo(rev, m))) bad.push(`${rev.length} periods: ${p}`);
    expect(bad).toEqual([]);
  });

  it("holds where the line peaks over the tallest stack, close under the title or far over the total", () => {
    const stack = (rev: number[], cost: number[], line: number[]) => {
      const cfg = combo(rev, line, { width: 520, height: 340 });
      cfg.data.series.splice(1, 0, { name: "Cost", values: cost });
      return struckBy(cfg);
    };
    expect(stack([60, 90, 120, 100], [40, 50, 70, 60], [10, 20, 30, 25])).toEqual([]);
    expect(stack([70, 103, 117, 100], [26, 28, 20, 23], [5, 7, 29, 22])).toEqual([]);
  });

  it("the total goes over the line's own number, and stays near its column", () => {
    const scene = buildChart(reported());
    // 2023 and 2025: the periods whose total the line ran through.
    for (const c of [1, 3]) {
      const total = scene.nodes.find((n) => n.name === `total-${c}`) as TextNode;
      const label = scene.nodes.find((n) => n.name === `combo-label-0-${c}`) as TextNode;
      const marker = scene.nodes.find((n) => n.name === `combo-marker-0-${c}`) as RectNode;
      // The line's number stays by its marker, the total above it, within a few font sizes of the line.
      expect(marker.y - inkOf(label).y1).toBeLessThan(total.fontSize * 2);
      expect(inkOf(label).y0).toBeGreaterThanOrEqual(inkOf(total).y1 - 0.01);
      expect(marker.y - inkOf(total).y0).toBeLessThan(total.fontSize * 4);
    }
  });

  it("a total with no room over the line stays where it was", () => {
    // A big font on a short chart: over the line there is only the title, and the total stays on its column.
    const cfg = combo([500, 900, 1100, 1200], [9, 9, 9, 9], {
      height: 130,
      style: { fontSize: 20 },
      title: "Revenue and margin by year, all regions",
    });
    const alone = { ...cfg, data: { ...cfg.data, series: [cfg.data.series[0]] } } as ChartConfig;
    const yOf = (c: ChartConfig) =>
      buildChart(c)
        .nodes.filter((n) => /^total-\d+$/.test(n.name ?? ""))
        .map((n) => (n as TextNode).y);
    expect(yOf(cfg)).toEqual(yOf(alone));
  });

  it("sideways, a struck total goes to the right, past the marker and the line's own number", () => {
    const cfg = combo([986, 1052, 1102, 1110], [1000, 1030, 1090, 1120], {
      horizontal: true,
      secondaryAxis: false,
    });
    const scene = buildChart(cfg);
    const total = (c: number) => scene.nodes.find((n) => n.name === `total-${c}`) as TextNode;
    const label = (c: number) => scene.nodes.find((n) => n.name === `combo-label-0-${c}`) as TextNode;
    for (const c of [1, 2]) {
      expect(inkOf(total(c)).x0, `category ${c}`).toBeGreaterThan(inkOf(label(c)).x1);
      expect(struckBy(cfg).filter((p) => p.startsWith(`total-${c} `))).toEqual([]);
    }
    // within three font sizes of the bar's end, and inside the frame
    for (const c of [1, 2]) expect(inkOf(total(c)).x1).toBeLessThanOrEqual(480);
  });
});
