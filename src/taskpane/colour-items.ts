import { seriesNamesOf } from "./datasheet";
import { state } from "./pane-state";

/**
 * WHAT THE COLOUR PICKERS ARE FOR, KIND BY KIND.
 *
 * The panel listed one picker per datasheet row on every kind. A kind only honours a
 * series colour where a mark maps to a series (docs/MANUAL.md, "Not drawn by"), so
 * fourteen kinds listed pickers that coloured nothing, the violin listed its ten
 * sample rows (the first of which recoloured EVERY violin) and the box plot coloured
 * from one of its five summary rows. A picker is listed here only for something the
 * kind colours, and writes exactly that item's colour.
 *
 *  - a series each: the column kinds, waterfall, Mekko, line, area, combo, radar
 *    (butterfly: its two sides; tile map: its one ramp, or each series of a glyph map)
 *  - a box each (box plot): its `colors` cells; a grouped box plot a group each,
 *    coloured by the first colour any row of the group names
 *  - a violin each: its `colors` cells, over the first series' colour for all
 *  - none: scatter, bubble, Gantt, heatmap, candlestick, and the kinds that colour
 *    by category from a palette or from `colors` they have no picker for (pie,
 *    doughnut, funnel, cascade, waffle, treemap, sunburst)
 */
export interface ColourItem {
  /** What the picker is captioned: a series, a box, a violin or a group. */
  caption: string;
  /** The colour the chart draws for it now, given the palette in force. */
  shown(palette: string[]): string;
  /** Make the chart draw it in `colour`. */
  set(colour: string): void;
}

const SERIES_KINDS = [
  "stacked",
  "clustered",
  "stacked100",
  "waterfall",
  "mekko",
  "line",
  "area",
  "combo",
  "radar",
  "butterfly",
  "tilemap",
  // Until the next change gives them the items they colour: one picker per row.
  "boxplot",
  "violin",
];

const wrap = (palette: string[], i: number): string => palette[i % palette.length];

/** The names the pickers carry: the sheet's series, `Series n` for a row with none. */
export function seriesCaptions(): string[] {
  return seriesNamesOf(state.sheet).map((name, i) => name || `Series ${i + 1}`);
}

/** How many series' colours the kind reads. */
function seriesRead(n: number): number {
  if (state.kind === "butterfly") return Math.min(n, 2);
  if (state.kind === "tilemap") return state.extras.tilemap?.glyph === "bars" ? n : Math.min(n, 1);
  return n;
}

/**
 * Where series `i` takes its palette colour from. A combo numbers its columns first
 * and then its lines (combo-base.ts: `cols.length + li`), whatever order the rows
 * are in, so a line that sits above a column in the sheet is not the palette's
 * colour at its row.
 */
function paletteSlot(i: number, n: number): number {
  if (state.kind !== "combo") return i;
  const overlay = (k: number) => ["line", "marker"].includes(state.seriesMeta[k]?.type ?? "");
  const rows = Array.from({ length: n }, (_, k) => k);
  const columns = rows.filter((k) => !overlay(k));
  return overlay(i) ? columns.length + rows.filter((k) => overlay(k) && k < i).length : columns.indexOf(i);
}

function seriesItems(): ColourItem[] {
  const names = seriesCaptions();
  return names.slice(0, seriesRead(names.length)).map((caption, i) => ({
    caption,
    shown: (palette) => state.seriesColors[i] ?? wrap(palette, paletteSlot(i, names.length)),
    set: (colour) => {
      state.seriesColors[i] = colour;
    },
  }));
}

/** The pickers the pane lists for the chart in `state`, in the order it lists them. */
export function colourItems(): ColourItem[] {
  return SERIES_KINDS.includes(state.kind) ? seriesItems() : [];
}
