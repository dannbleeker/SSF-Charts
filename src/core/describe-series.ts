import type { ChartConfig, Series } from "./types";
import { drawsCalendar } from "./layout/heatmap";

/** `describeChart` is public and may be handed a config nobody has cleaned. */
export const asList = <T>(x: T[] | undefined): T[] => (Array.isArray(x) ? x : []);

/**
 * The series a chart DRAWS, which is not always every row of the datasheet: the one-series kinds read
 * `series[0]` and nothing else, so a description that listed the rest told a screen reader about data
 * the picture never shows. The rules are the layouts' own (`layoutPie`, `layoutTilemap`, `flanksOf`, ...).
 */
export function drawnSeries(cfg: ChartConfig): Series[] {
  const all = cfg.data?.series ?? [];
  switch (cfg.kind) {
    case "pie": {
      // Angle is the first series; a `Radius` row (or the second series with `variableRadius`) is the radius.
      // A breakout and a doughnut ignore it, as `pieModel` does.
      const first = all[0]?.values ?? [];
      const breakout = asList(cfg.pie?.breakout).some(
        (c) => c >= 0 && c < (cfg.data?.categories?.length ?? 0) && (first[c] ?? 0) > 0,
      );
      const radius =
        all.find((s) => /^radius$/i.test(String(s.name ?? "").trim())) ??
        (cfg.pie?.variableRadius ? all[1] : undefined);
      return radius && !breakout ? [...new Set([all[0], radius])].filter(Boolean) : all.slice(0, 1);
    }
    case "doughnut":
    case "waffle":
    case "funnel":
    case "treemap":
    case "sunburst":
    case "cascade":
      return all.slice(0, 1);
    case "tilemap":
      return cfg.tilemap?.glyph === "bars" && all.length > 1 ? all : all.slice(0, 1);
    case "butterfly":
      return cfg.butterfly?.split != null ? all : all.slice(0, 2);
    case "heatmap":
      return cfg.data && drawsCalendar(cfg) ? all.slice(0, 1) : all;
    default:
      return all;
  }
}

/** "N things" for what is drawn, naming those that have a name: "3 data series, 2 named: A, B". */
export function countNamed(n: number, noun: string, names: string[], list: (xs: string[]) => string): string {
  if (n === 0) return "";
  if (names.length === 0) return `${n} ${noun}`;
  return names.length === n ? `${n} ${noun}: ${list(names)}` : `${n} ${noun}, ${names.length} named: ${list(names)}`;
}
