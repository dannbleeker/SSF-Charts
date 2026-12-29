/**
 * Where the difference arrow stands was read off the point alone, and what the layout writes beside that point was decided elsewhere:
 * the arrow of a sparkline, a small slope or a bump chart went through the last value or the line's name.
 */
import { expect, it } from "vitest";
import { buildChart } from "../src/core/chart";
import type { ChartConfig } from "../src/core/types";
import { inkOf } from "./helpers/label-ink";

const YEARS = ["2021", "2022", "2023", "2024", "2025"];
const revenue = { name: "Revenue", values: [40, 55, 48, 70, 86] };
const cost = { name: "Operating cost", values: [30, 35, 38, 44, 50] };
const ends = (s: typeof revenue) => ({ ...s, values: [s.values[0], s.values[4]] });
const chart = (
  series: ChartConfig["data"]["series"],
  decorations: ChartConfig["decorations"],
  over: Partial<ChartConfig> = {},
): ChartConfig => {
  const n = series[0].values.length;
  const difference = { from: 0, to: n - 1 };
  const data = { categories: YEARS.slice(0, n), series };
  return { kind: "line", width: 420, height: 260, data, decorations: { difference, ...decorations }, ...over };
};
const small = { width: 240, height: 160 };
const cases: Record<string, ChartConfig> = {
  "a sparkline": chart([revenue], { sparkline: true }, { width: 240, height: 100 }),
  "a wide sparkline": chart([revenue], { sparkline: true }, { width: 900, height: 500 }),
  "a sparkline of long values": chart([{ name: "A", values: [4000, 5000, 4800, 7000, 45200] }], { sparkline: true }),
  "a table of sparklines": chart([revenue, cost], { sparkline: true }, { multiples: { columns: 1 } }),
  "two lines with numbers": chart(
    [
      { name: "A", values: [900, 1000, 1200, 1400, 1600] },
      { name: "B", values: [800, 900, 1000, 1300, 1550] },
    ],
    { segmentLabels: true, seriesLabels: true },
  ),
  "a small slope": chart([ends(revenue), ends(cost)], { slope: true }, small),
  "a slope": chart([ends(revenue), ends(cost)], { slope: true }),
  "a small bump chart": chart([revenue, cost], { bump: true }, small),
  "a bump chart": chart([revenue, cost], { bump: true }),
};
for (const [what, cfg] of Object.entries(cases))
  it(`${what}: the arrow goes through nothing that is written`, () => {
    const { nodes } = buildChart(cfg);
    const arrows = nodes.flatMap((n) => (n.kind === "line" && n.name?.endsWith("diff-line") ? [n] : []));
    expect(arrows.length).toBeGreaterThan(0);
    for (const a of arrows)
      for (const t of nodes) {
        if (t.kind !== "text" || !t.text.trim()) continue;
        const ink = inkOf(t);
        const struck = a.x1 > ink.x0 && a.x1 < ink.x1 && Math.max(a.y1, a.y2) > ink.y0 && Math.min(a.y1, a.y2) < ink.y1;
        expect(struck, t.text).toBe(false);
      }
  });
