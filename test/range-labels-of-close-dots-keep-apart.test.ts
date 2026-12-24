import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { inkOf, textsOf } from "./helpers/label-ink";

/**
 * A sideways range with its two dots close: the near dot's label is lifted off the
 * connector and reached over the other dot, where it met (or covered) the label
 * beside that dot ("After 22" against "Before 25" with `labelContent` series and
 * value). It is kept clear: lifted between the dots where it fits there, on its
 * dot's free side where it does not.
 */

const chart = (width: number, gap: number, reversed: boolean, content: ("series" | "value")[]): ChartConfig => {
  // A far-off last category keeps the dots under test away from the scale's edge, where both labels flip.
  const a = [22, 30, 14, 90];
  const b = a.map((v, i) => (i === 3 ? 80 : reversed ? v - gap : v + gap));
  return {
    kind: "clustered",
    width,
    height: 300,
    horizontal: true,
    data: {
      categories: ["North", "South", "East", "Far"],
      series: [
        { name: "Before", values: a },
        { name: "After", values: b },
      ],
    },
    decorations: { barStyle: "range", segmentLabels: true, labelContent: content },
  } as ChartConfig;
};

describe("range labels of two close dots", () => {
  it("never touch, over widths, gaps, orders and label contents", () => {
    const bad: string[] = [];
    for (const width of [320, 400, 480, 560, 640])
      for (const gap of [0.5, 1, 2, 3, 5, 8, 12])
        for (const reversed of [false, true])
          for (const content of [["value"], ["series", "value"]] as ("series" | "value")[][]) {
            const texts = textsOf(buildChart(chart(width, gap, reversed, content)));
            for (let c = 0; c < 3; c++) {
              const l0 = texts.find((t) => t.name === `label-0-${c}`);
              const l1 = texts.find((t) => t.name === `label-1-${c}`);
              if (!l0 || !l1) continue;
              const p = inkOf(l0);
              const q = inkOf(l1);
              const gx = Math.max(p.x0, q.x0) - Math.min(p.x1, q.x1);
              const gy = Math.max(p.y0, q.y0) - Math.min(p.y1, q.y1);
              if (gx < 0.5 && gy < 0.5) bad.push(`${width} gap ${gap} ${reversed ? "rev" : "fwd"} ${content} c${c}`);
            }
          }
    expect(bad).toEqual([]);
  });
});
