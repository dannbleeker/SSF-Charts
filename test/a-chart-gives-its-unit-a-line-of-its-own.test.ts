import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import { CHART_KINDS, sampleConfig } from "../src/core/samples";
import type { ChartConfig, ChartKind } from "../src/core/types";
import { inkOf } from "./helpers/label-ink";

/**
 * The plot gives up a line for the unit of its axis. Upright charts did and sideways ones did not: "Mio. kr." stood on the first
 * shop's name. And it was given only where the axis shows its numbers, which is not the default, while the unit is drawn either
 * way: behind the first column, or not at all where it has two lines.
 */
const SHOPS = "Aarhus Bruuns,Aalborg,Odense,Esbjerg,Kolding,Vejle,Randers,Herning,Horsens,Silkeborg".split(",");
const chart = (kind: ChartKind, unit: string | undefined, more: Partial<ChartConfig>): ChartConfig => {
  const sample = sampleConfig(kind);
  // The first is the highest: its number stands nearest to the unit.
  const many = ["clustered", "stacked", "stacked100", "line", "area", "waterfall", "combo"].includes(kind);
  const series: ChartConfig["data"]["series"] = [{ name: "Omsætning", values: SHOPS.map((_, i) => 30 - i) }];
  if (kind === "combo") series.push({ name: "Mål", values: SHOPS.map((_, i) => 32 - i), type: "line" });
  const data = many ? { categories: SHOPS, series } : sample.data;
  const decorations = { ...sample.decorations, cagr: undefined, ...more.decorations };
  return { ...sample, data, title: undefined, valueAxisTitle: unit, ...more, decorations };
};
const unitOf = (cfg: ChartConfig) => buildChart(cfg).nodes.find((n) => n.name === "value-axis-title");
const large = { width: 900, height: 500 };
const all = CHART_KINDS.map((k) => k.kind).flatMap((kind) => [false, true].map((horizontal) => ({ kind, horizontal })));
const hasUnit = (c: { kind: ChartKind; horizontal: boolean }) =>
  !!unitOf(chart(c.kind, "kr.", { ...large, horizontal: c.horizontal, decorations: { valueAxis: true } }));
const drawn = all.filter(hasUnit);

it("asks the kinds that have one", () => expect(drawn.length).toBeGreaterThan(12));

for (const { kind, horizontal } of drawn)
  for (const unit of ["Omsætning mio. kr.", "Mio. kr.\nfaste priser"])
    for (const size of [{ width: 480, height: 300 }, large])
      for (const valueAxis of [true, false])
        for (const seriesLabels of [true, false])
          for (const title of [undefined, "Salg"])
            it.each([true, false])(
              `${kind}${horizontal ? " sideways" : ""}, ${size.width} wide, ${unit.length} letters${valueAxis ? ", axis" : ""}${seriesLabels ? ", names" : ""}${title ? ", title" : ""}, numbers: %s`,
              (segmentLabels) => {
                const decorations = { valueAxis, seriesLabels, segmentLabels };
                const { nodes } = buildChart(chart(kind, unit, { ...size, title, horizontal, decorations }));
                const node = nodes.find((n) => n.name === "value-axis-title");
                if (node?.kind !== "text") throw new Error("no unit");
                const mine = inkOf(node);
                for (const n of nodes) {
                  if (n === node || (n.kind === "text" && !n.text.trim())) continue;
                  if (n.kind !== "text" && n.kind !== "rect") continue;
                  const ink = n.kind === "text" ? inkOf(n) : { x0: n.x, x1: n.x + n.w, y0: n.y, y1: n.y + n.h };
                  const wide = Math.min(ink.x1, mine.x1) - Math.max(ink.x0, mine.x0);
                  const high = Math.min(ink.y1, mine.y1) - Math.max(ink.y0, mine.y0);
                  expect(wide > 0.5 && high > 0.5, `on ${n.name}`).toBe(false);
                }
              },
            );

it.each(all.filter((c) => !hasUnit(c)))(
  "a $kind (sideways: $horizontal) has no unit, and gives up nothing for one",
  (c) => {
    const nodes = (unit?: string) => buildChart(chart(c.kind, unit, { ...large, horizontal: c.horizontal })).nodes;
    expect(nodes("kr.")).toEqual(nodes());
  },
);
