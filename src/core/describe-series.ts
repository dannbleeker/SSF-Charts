import type { ChartConfig, Series } from "./types";
import { labelText } from "./authored-text";
import { calendarCategories, drawsCalendar } from "./layout/heatmap";
import { boxplotRowsAreObservations } from "./layout/boxplot";
import { butterflyDraws } from "./layout/butterfly";
import { splitBandRows } from "./layout/line-draw";
import { tileCategories } from "./layout/tilemap-layouts";
import { tilemapDrawsBars } from "./layout/tilemap";
import { columnPositiveTotal } from "./layout/totals";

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
        all.find((s) => /^radius$/i.test(labelText(s.name).trim())) ?? (cfg.pie?.variableRadius ? all[1] : undefined);
      return radius && !breakout ? [...new Set([all[0], radius])].filter(Boolean) : all.slice(0, 1);
    }
    // A Gantt's rows are its tasks' dates and links, not series.
    case "gantt":
      return [];
    case "doughnut":
    case "waffle":
    case "funnel":
    case "treemap":
    case "sunburst":
    case "cascade":
      return all.slice(0, 1);
    case "tilemap":
      return tilemapDrawsBars(cfg) ? all : all.slice(0, 1);
    case "butterfly":
      return all.slice(0, butterflyDraws(cfg.butterfly, all.length));
    case "heatmap":
      return cfg.data && drawsCalendar(cfg) ? all.slice(0, 1) : all;
    // The band rows are drawn as one ribbon behind the lines.
    case "line":
    case "area":
      return withNumbers(cfg.data ? splitBandRows(cfg.data).data.series : all);
    case "stacked":
    case "clustered":
    case "stacked100":
    case "combo":
    case "mekko":
    case "waterfall":
    case "scatter":
    case "bubble":
    case "candlestick":
    case "boxplot":
    case "violin":
      return withNumbers(all);
    default:
      return all;
  }
}

/** The rows with a number in them: one with none draws nothing and has no name on the chart (`legendSeriesIndexes`). All of them where none has. */
function withNumbers(rows: Series[]): Series[] {
  const drawn = rows.filter((s) => asList(s?.values).some((v) => v != null));
  return drawn.length ? drawn : rows;
}

/** "N things" for what is drawn, naming those that have a name: "3 data series, 2 named: A, B". */
export function countNamed(n: number, noun: string, names: string[], list: (xs: string[]) => string): string {
  if (n === 0) return "";
  if (names.length === 0) return `${n} ${noun}`;
  return names.length === n ? `${n} ${noun}: ${list(names)}` : `${n} ${noun}, ${names.length} named: ${list(names)}`;
}

/**
 * The categories a layout actually DRAWS, as indices: a pie, doughnut, treemap or sunburst gives a category with a zero,
 * negative or blank value no slice or tile (the layouts clamp to 0 and keep only what is above it), a Marimekko one with no
 * height or no width no column, a tile map draws a region once and only where its grid has it, and a scatter a point only with both an X and a Y. Every other kind keeps all.
 */
export function drawnCategoryIndices(cfg: ChartConfig): number[] {
  const cats = asList(cfg.data?.categories);
  const all = cats.map((_, i) => i);
  if (cfg.kind === "gantt") {
    // A row with no Start, End or Milestone is a section or lane header, not a task; with no bar data at all keep every row.
    const rowOf = (re: RegExp) => asList(cfg.data?.series).find((s) => re.test(labelText(s.name).trim()))?.values ?? [];
    const [st, en, ms] = [/^start$/i, /^end$/i, /^milestone$/i].map(rowOf);
    const tasks = all.filter((i) => st[i] != null || en[i] != null || ms[i] != null);
    return tasks.length ? tasks : all;
  }
  if (cfg.kind === "tilemap") return tileCategories(cfg, tilemapDrawsBars(cfg)) ?? all;
  if (cfg.kind === "heatmap") return calendarCategories(cfg) ?? all;
  if (cfg.kind === "scatter" || cfg.kind === "bubble") {
    const [xs, ys] = [/^x$/i, /^y$/i].map(
      (re) => asList(cfg.data?.series).find((s) => re.test(labelText(s.name).trim()))?.values,
    );
    return xs && ys ? all.filter((i) => xs[i] != null && ys[i] != null) : all;
  }
  if (cfg.kind === "mekko") {
    const widths = asList(cfg.data?.xExtent);
    const units = widths.some((v) => v != null && v > 0);
    return all.filter((i) => columnPositiveTotal(asList(cfg.data?.series), i) > 0 && (!units || (widths[i] ?? 0) > 0));
  }
  if (cfg.kind !== "pie" && cfg.kind !== "doughnut" && cfg.kind !== "treemap" && cfg.kind !== "sunburst") return all;
  const values = asList(cfg.data?.series?.[0]?.values);
  return all.filter((i) => Math.max(0, values[i] ?? 0) > 0);
}

/** A series named in words: a box plot's summary row packs its box behind a "|" ("Q1 | 2025"). */
export const spokenSeries = (kind: string, name: string): string => {
  const [row, box] = kind === "boxplot" && typeof name === "string" ? name.split("|").map((x) => x.trim()) : [name];
  return row && box ? `${row} (${box})` : name;
};

/**
 * A category named in words. Four kinds pack levels into one name with "|": "Group | Item" (sunburst, nested treemap),
 * "Stage | Drop label | Group" (cascade), "Activity | Owner | Remark" (Gantt). Read aloud the bars are noise.
 */
export function spokenCategory(kind: string, name: string): string {
  if (typeof name !== "string") return name;
  if (kind === "gantt") name = name.replace(/^\s*>+\s*/, "");
  if (!name.includes("|")) return name;
  const p = name.split("|").map((x) => x.trim());
  switch (kind) {
    case "sunburst":
    case "treemap": {
      const item = p.slice(1).filter(Boolean).join(" ");
      return item && p[0] ? `${item} in ${p[0]}` : item || p[0];
    }
    case "cascade":
      return p[2] ? `${p[0]} (${p[2]})` : p[0];
    case "gantt": {
      const act = p[0].replace(/^>+\s*/, "");
      return p[1] ? `${act} (${p[1]})` : act;
    }
    default:
      return name;
  }
}

/** What one column of this kind's datasheet is on the chart, and several. */
export const categoryNoun = (kind: string): [one: string, many: string] =>
  kind === "scatter" || kind === "bubble"
    ? ["point", "points"]
    : kind === "gantt"
      ? ["task", "tasks"]
      : ["category", "categories"];

/** Whether a chart's datasheet rows are observations (a violin's, a raw-sample box plot's) and not named series. */
export function rowsAreObservations(cfg: ChartConfig): boolean {
  return cfg.kind === "violin" || (cfg.kind === "boxplot" && boxplotRowsAreObservations(asList(cfg.data?.series)));
}
