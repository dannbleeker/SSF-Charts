import { carriedRowRoles } from "../core/chart";
import { butterflyDraws } from "../core/layout/butterfly";
import { tilemapDrawsBars } from "../core/layout/tilemap";
import { cellCount, PREVIEW_PAUSE_CELLS } from "./sheet-data-memo";
import { categoriesOf, seriesNamesOf } from "./sheet-model";
import { currentConfig, state } from "./pane-state";

/**
 * WHAT THE COLOUR PICKERS ARE FOR, KIND BY KIND. A kind only honours a series colour where a mark maps to a series (docs/MANUAL.md,
 * "Not drawn by"), so a picker is listed here only for something the kind colours, and writes exactly that item's colour.
 *
 *  - a series each: the column kinds, waterfall, Mekko, line, area, combo, radar
 *    (butterfly: the series on its two sides; tile map: its one ramp, or each series of a glyph map)
 *  - a box each (box plot): its `colors` cells; a grouped box plot a group each,
 *    coloured by the first colour any row of the group names
 *  - a violin each: its `colors` cells, over the first series' colour for all
 *  - a bar each (radar with `bars` and ONE series): its `colors` cells; with several series
 *    the bars are coloured by series and a series each is listed as usual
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
];

const wrap = (palette: string[], i: number): string => palette[i % palette.length];

/** The names the pickers carry: the sheet's series, `Series n` for a row with none. */
function seriesCaptions(): string[] {
  return seriesNamesOf(state.sheet).map((name, i) => name || `Series ${i + 1}`);
}

/** How many series' colours the kind reads. */
function seriesRead(n: number): number {
  if (state.kind === "butterfly") return butterflyDraws(state.extras.butterfly, n);
  // A sheet too large to preview is not read whole on each key just to count pickers: every series gets one.
  if (state.kind === "tilemap")
    return cellCount(state.sheet) > PREVIEW_PAUSE_CELLS || tilemapDrawsBars(currentConfig()) ? n : Math.min(n, 1);
  return n;
}

/**
 * Where series `i` takes its palette colour from. A combo numbers its columns first and then its lines, whatever order the rows are
 * in, so a line that sits above a column in the sheet is not the palette's colour at its row.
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
  // A row the engine turns into error bars, target marks or a band is not a series and has no colour of its own; the rest
  // take the palette by their place among the DRAWN series.
  const roles = carriedRowRoles(state.kind, seriesNamesOf(state.sheet));
  const slots = roles.map((_, i) => roles.slice(0, i).filter((r) => !r).length);
  return names.slice(0, seriesRead(names.length)).flatMap((caption, i) =>
    roles[i]
      ? []
      : [
          {
            caption,
            shown: (palette) => state.seriesColors[i] ?? wrap(palette, paletteSlot(slots[i], names.length)),
            set: (colour) => {
              state.seriesColors[i] = colour;
            },
          },
        ],
  );
}

/** The group a box plot row belongs to: what follows its "|", "" when it has none. */
const groupOf = (name: string): string => (name.includes("|") ? name.split("|").slice(1).join("|").trim() : "");

function groupItems(names: string[], groups: string[]): ColourItem[] {
  return groups.map((group, gi) => {
    const rows = names.flatMap((n, i) => (groupOf(n) === group ? [i] : []));
    return {
      caption: group || "No group",
      shown: (palette) => state.seriesColors[rows.find((i) => state.seriesColors[i]) ?? -1] ?? wrap(palette, gi),
      // The group's first row, so that it is the first row of the group that names a colour.
      set: (colour) => {
        state.seriesColors[rows[0]] = colour;
      },
    };
  });
}

/** The per-cell `colors` of the series at `at`, grown to one slot per category (a hole is "the default"). */
function cellColours(at: number, n: number): (string | null)[] {
  const meta = (state.seriesMeta[at] ??= {});
  // A list only: an imported `colors` can be a string, and a string indexes into one-character cells.
  const old: unknown = meta.colors;
  const cells = Array.isArray(old) ? (old as (string | null | undefined)[]) : [];
  return (meta.colors = Array.from({ length: n }, (_, c) => cells[c] ?? null));
}

function categoryItems(kind: "boxplot" | "violin"): ColourItem[] {
  const categories = categoriesOf(state.sheet);
  const firstWith = (test: (colors: (string | null)[]) => boolean) =>
    state.seriesMeta.findIndex((m) => Array.isArray(m?.colors) && test(m.colors));
  return categories.map((category, c) => ({
    caption: category || `${kind === "violin" ? "Violin" : "Box"} ${c + 1}`,
    shown: (palette) => {
      const own = state.seriesColors.find((x) => x);
      if (kind === "violin") {
        const at = firstWith((colors) => !!colors[c]);
        return (at >= 0 ? state.seriesMeta[at]?.colors?.[c] : undefined) ?? own ?? wrap(palette, c);
      }
      const at = firstWith(() => true);
      return (at >= 0 ? state.seriesMeta[at]?.colors?.[c] : undefined) ?? own ?? wrap(palette, 0);
    },
    // A violin reads the first series that names a cell, so row 0 wins; a box plot reads
    // the first series that has a list at all, so that list is the one written to.
    set: (colour) => {
      const at =
        kind === "violin"
          ? 0
          : Math.max(
              0,
              firstWith(() => true),
            );
      cellColours(at, categories.length)[c] = colour;
    },
  }));
}

/**
 * A one-series radial-bars radar: the bars are coloured by CATEGORY, from the series' `colors` cell or the palette at the category's
 * position, and never from its one `color`.
 */
function barCategoryItems(): ColourItem[] {
  return categoriesOf(state.sheet).map((category, c, all) => ({
    caption: category || `Bar ${c + 1}`,
    shown: (palette) => {
      const own: unknown = state.seriesMeta[0]?.colors;
      const cell = Array.isArray(own) ? own[c] : undefined;
      return (typeof cell === "string" ? cell : undefined) ?? wrap(palette, c);
    },
    set: (colour) => {
      cellColours(0, all.length)[c] = colour;
    },
  }));
}

/** The pickers the pane lists for the chart in `state`, in the order it lists them. */
export function colourItems(): ColourItem[] {
  if (state.kind === "radar" && state.extras.radar?.bars && seriesCaptions().length === 1) return barCategoryItems();
  if (state.kind === "violin") return categoryItems("violin");
  if (state.kind === "boxplot") {
    const names = seriesCaptions();
    const groups = [...new Set(names.map(groupOf))];
    return groups.length > 1 ? groupItems(names, groups) : categoryItems("boxplot");
  }
  return SERIES_KINDS.includes(state.kind) ? seriesItems() : [];
}
