import { describe, expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { EllipseNode } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";
import { inkOf, sharedInk, textsOf } from "./helpers/label-ink";

/**
 * A clustered dot or lollipop chart whose series have close values: the label beside a dot stood where the next
 * series' dot stood ("1.250" over the "1.300" dot beside it). A label goes to its free side, over or under its dot,
 * or is dropped; none shares ink with another series' dot or with another label.
 */

const cats = ["Jan", "Feb", "Mar", "Apr", "Maj", "Jun"];
const values = [
  [1250, 1340, 1180, 1420, 1510, 1390],
  [1300, 1300, 1300, 1400, 1400, 1400],
  [1280, 1320, 1250, 1380, 1450, 1410],
];

const chart = (barStyle: string, nSeries: number, horizontal: boolean): ChartConfig =>
  ({
    kind: "clustered",
    width: 480,
    height: 300,
    horizontal,
    data: {
      categories: cats,
      series: values.slice(0, nSeries).map((v, i) => ({ name: `S${i}`, values: v })),
    },
    decorations: { barStyle, segmentLabels: true, totals: false },
  }) as unknown as ChartConfig;

describe("dot and lollipop labels of close values", () => {
  for (const barStyle of ["dot", "lollipop"])
    for (const nSeries of [2, 3])
      for (const horizontal of [false, true])
        it(`keep clear of the other dots and labels: ${barStyle}, ${nSeries} series${horizontal ? ", sideways" : ""}`, () => {
          const scene = buildChart(chart(barStyle, nSeries, horizontal));
          const dots = scene.nodes.filter((n): n is EllipseNode => n.kind === "ellipse" && /^seg-/.test(n.name ?? ""));
          const labels = textsOf(scene).filter((t) => /^label-\d+-\d+$/.test(t.name ?? ""));
          expect(labels.length, "labels were dropped wholesale").toBeGreaterThan(cats.length);
          const bad: string[] = [];
          for (const t of labels) {
            const ink = inkOf(t);
            for (const d of dots) {
              if (d.name === `seg-${t.name!.slice(6)}`) continue;
              const w = Math.min(ink.x1, d.cx + d.rx) - Math.max(ink.x0, d.cx - d.rx);
              const h = Math.min(ink.y1, d.cy + d.ry) - Math.max(ink.y0, d.cy - d.ry);
              if (w > 0.5 && h > 0.5) bad.push(`${t.name} "${t.text}" over ${d.name}`);
            }
            for (const u of labels) if (u.name! > t.name! && sharedInk(t, u) > 1) bad.push(`${t.name} / ${u.name}`);
          }
          expect(bad).toEqual([]);
        });
});
