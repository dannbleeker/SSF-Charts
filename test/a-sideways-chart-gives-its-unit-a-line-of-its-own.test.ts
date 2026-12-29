import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { CHART_KINDS, sampleConfig } from "../src/core/samples";
import type { ChartConfig, ChartKind } from "../src/core/types";
import { inkOf } from "./helpers/label-ink";

/** Upright, the plot gives up a line for the unit of its axis. On its side it did not: "Mio. kr." stood on the first shop's name, and a unit of two lines was left out. */
const SHOPS = [
  "Aarhus Bruuns",
  "Aalborg",
  "Odense",
  "Esbjerg",
  "Kolding",
  "Vejle",
  "Randers",
  "Herning",
  "Horsens",
  "Silkeborg",
];
const chart = (kind: ChartKind, unit: string, more: Partial<ChartConfig>): ChartConfig => {
  const sample = sampleConfig(kind);
  const many = ["clustered", "stacked", "stacked100"].includes(kind);
  const data = many
    ? { categories: SHOPS, series: [{ name: "Omsætning", values: SHOPS.map((_, i) => 30 - i) }] }
    : sample.data;
  return {
    ...sample,
    data,
    title: undefined,
    horizontal: true,
    valueAxisTitle: unit,
    ...more,
    decorations: { ...sample.decorations, valueAxis: true, ...more.decorations },
  };
};
const unitOf = (cfg: ChartConfig) => buildChart(cfg).nodes.find((n) => n.name === "value-axis-title");
const kinds = CHART_KINDS.map((k) => k.kind).filter((kind) =>
  unitOf(chart(kind, "Mio. kr.", { width: 900, height: 500 })),
);

it("asks the kinds that have one", () => expect(kinds.length).toBeGreaterThan(5));

for (const kind of kinds)
  for (const unit of ["Mio. kr.", "Mio. kr.\nfaste priser"])
    for (const size of [
      { width: 480, height: 300 },
      { width: 900, height: 500 },
    ])
      for (const seriesLabels of [true, false])
        it(`${kind}, ${size.width} wide, ${unit.length} letters${seriesLabels ? ", legend" : ""}`, () => {
          const { nodes } = buildChart(chart(kind, unit, { ...size, decorations: { seriesLabels } }));
          const title = nodes.find((n) => n.name === "value-axis-title");
          if (title?.kind !== "text") throw new Error("no unit");
          const mine = inkOf(title);
          for (const n of nodes) {
            if (n === title || n.kind !== "text" || !n.text.trim()) continue;
            const ink = inkOf(n);
            const over =
              Math.min(ink.x1, mine.x1) - Math.max(ink.x0, mine.x0) > 0.5 &&
              Math.min(ink.y1, mine.y1) - Math.max(ink.y0, mine.y0) > 0.5;
            expect(over, `on ${n.name} "${n.text}"`).toBe(false);
          }
        });
