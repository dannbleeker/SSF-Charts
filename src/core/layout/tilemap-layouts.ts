import { plainParts } from "../config-parts";
import type { ChartConfig } from "../types";

/**
 * Tile-grid cartogram layouts: [col, row], 0-indexed, col = west→east, row = north→south.
 *
 * US: the widely syndicated 51-tile layout (50 states + DC), with Alaska and Hawaii detached at the top and
 * bottom left and Maine top-right, so the silhouette still reads as the US. EUROPE: the geofacet europe_countries_grid1 layout (41
 * countries); "eu" is the same grid filtered to the 27 EU member states. WORLD: 10 macro-regions preserving
 * real-world relative bearing.
 */
export type TileLayout = Record<string, [number, number]>;

export const US_TILES: TileLayout = {
  AK: [0, 0],
  ME: [11, 0],
  VT: [9, 1],
  NH: [10, 1],
  MA: [11, 1],
  WA: [1, 2],
  MT: [2, 2],
  ND: [3, 2],
  SD: [4, 2],
  MN: [5, 2],
  WI: [6, 2],
  MI: [7, 2],
  NY: [9, 2],
  CT: [10, 2],
  RI: [11, 2],
  OR: [1, 3],
  ID: [2, 3],
  WY: [3, 3],
  NE: [4, 3],
  IA: [5, 3],
  IL: [6, 3],
  IN: [7, 3],
  OH: [8, 3],
  PA: [9, 3],
  NJ: [10, 3],
  CA: [0, 4],
  NV: [1, 4],
  UT: [2, 4],
  CO: [3, 4],
  KS: [4, 4],
  MO: [5, 4],
  KY: [6, 4],
  WV: [7, 4],
  DC: [8, 4],
  MD: [9, 4],
  DE: [10, 4],
  AZ: [2, 5],
  NM: [3, 5],
  OK: [4, 5],
  AR: [5, 5],
  TN: [6, 5],
  VA: [7, 5],
  NC: [8, 5],
  TX: [3, 6],
  LA: [4, 6],
  MS: [5, 6],
  AL: [6, 6],
  GA: [7, 6],
  SC: [8, 6],
  HI: [0, 7],
  FL: [7, 7],
};

export const EUROPE_TILES: TileLayout = {
  IS: [0, 0],
  NO: [4, 0],
  SE: [5, 0],
  FI: [6, 0],
  EE: [7, 1],
  IE: [0, 2],
  GB: [1, 2],
  NL: [3, 2],
  DK: [4, 2],
  LV: [7, 2],
  BE: [3, 3],
  DE: [4, 3],
  CZ: [5, 3],
  PL: [6, 3],
  LT: [7, 3],
  BY: [8, 3],
  RU: [9, 3],
  FR: [2, 4],
  LU: [3, 4],
  AT: [4, 4],
  SK: [5, 4],
  RS: [6, 4],
  RO: [7, 4],
  UA: [8, 4],
  PT: [0, 5],
  ES: [1, 5],
  CH: [3, 5],
  SI: [4, 5],
  HU: [5, 5],
  BA: [6, 5],
  BG: [7, 5],
  MD: [8, 5],
  IT: [3, 6],
  HR: [5, 6],
  ME: [6, 6],
  MK: [7, 6],
  TR: [8, 6],
  MT: [2, 7],
  AL: [6, 7],
  GR: [7, 7],
  CY: [9, 7],
};

/** The 27 EU member states (a filter of EUROPE_TILES). */
const EU_MEMBERS = new Set([
  "AT",
  "BE",
  "BG",
  "HR",
  "CY",
  "CZ",
  "DK",
  "EE",
  "FI",
  "FR",
  "DE",
  "GR",
  "HU",
  "IE",
  "IT",
  "LV",
  "LT",
  "LU",
  "MT",
  "NL",
  "PL",
  "PT",
  "RO",
  "SK",
  "SI",
  "ES",
  "SE",
]);

export const EU_TILES: TileLayout = Object.fromEntries(
  Object.entries(EUROPE_TILES).filter(([code]) => EU_MEMBERS.has(code)),
) as TileLayout;

export const WORLD_TILES: TileLayout = {
  NA: [1, 0],
  EU: [3, 0],
  CIS: [5, 0],
  MEA: [3, 1],
  SA: [4, 1],
  EA: [5, 1],
  LATAM: [1, 2],
  SSA: [3, 2],
  SEA: [5, 2],
  OCE: [5, 3],
};

/** Codes people write for a tile that is named otherwise: the UK for GB, Greece for GR (the EU's own code). */
const CODE_ALIASES: Record<string, string> = { UK: "GB", EL: "GR" };

/** A category as the tile it names: trimmed, upper-cased, and with a common variant read as the code the tiles use. */
export function tileCode(category: string): string {
  const code = category.trim().toUpperCase();
  return Object.prototype.hasOwnProperty.call(CODE_ALIASES, code) ? CODE_ALIASES[code] : code;
}

export const TILE_LAYOUTS: Record<string, TileLayout> = {
  us: US_TILES,
  europe: EUROPE_TILES,
  eu: EU_TILES,
  world: WORLD_TILES,
};

/**
 * Auto-detect the layout from region codes when `map` is omitted: the layout matching ≥90% of the provided codes,
 * with a clear margin over the runner-up. "world" is never auto-detected (its macro codes collide with ISO-2).
 */
export function detectLayout(codes: string[]): "us" | "eu" | "europe" | null {
  if (!codes.length) return null;
  const upper = codes.map(tileCode);
  const score = (layout: TileLayout) => upper.filter((c) => c in layout).length / upper.length;
  const us = score(US_TILES);
  const eu = score(EU_TILES);
  const europe = score(EUROPE_TILES);
  // The runner-up margin, across geographies only: the EU grid is a subset of Europe, so an EU-only set matches both
  // by construction and the tighter frame is the intended pick. But codes like DE/MD/ME/MT are valid ISO-2 AND US
  // postal codes, so when both geographies clear the bar the codes do not name one: fall through to the "set map: …"
  // hint rather than guess.
  if (us >= 0.9 && Math.max(eu, europe) >= 0.9) return null;
  // Otherwise most-specific first.
  if (us >= 0.9) return "us";
  // The tighter EU frame is for an EU-ONLY set, one the EU grid matches as well as Europe does: `layoutTilemap` keeps
  // only the codes its grid has, so "eu" for ten codes of which one is GB would silently drop the tenth. A code in
  // neither grid (a typo) counts against both, so it cannot argue for the wider one.
  if (eu >= 0.9 && eu >= europe) return "eu";
  if (europe >= 0.9) return "europe";
  return null;
}

/** A tile map's categories as the text they are drawn as: a config straight from a file may hold anything. */
const asCodes = (categories: readonly unknown[]): string[] => categories.map((c) => String(c ?? ""));

/**
 * The grid a tile map draws: the pinned `map`, unless it matches fewer than HALF of the codes and the codes name a layout of
 * their own. A pin most of the data disagrees with is a stale one (the pane has no control for `map`, and its sample pins
 * "europe"), so the data decides, through `detectLayout`, which needs 90% of the codes to agree.
 *
 * "None" was the wrong line: DE, MD, ME, MT and AL are states and countries both, so the fifty states kept a map of Europe, with
 * Delaware's number on Germany. A pin that matches more stays: that is a chart with a few typos in it, and the author's `map` is the
 * better guess. Nor does a code set that names no layout move a pin (detection never answers "world"): a pin that
 * matches nothing keeps its grid of grey tiles.
 *
 * Own properties only: `map: "constructor"` is no layout and must not reach `Object.prototype`.
 */
export function resolveTileLayout(pinned: string | undefined, categories: readonly unknown[]): TileLayout | undefined {
  const named = (key: string | null | undefined): TileLayout | undefined =>
    key && Object.prototype.hasOwnProperty.call(TILE_LAYOUTS, key) ? TILE_LAYOUTS[key] : undefined;
  const pinnedLayout = named(pinned);
  // A blank category is none: columns left empty in the sheet have no say in whose map this is.
  const given = asCodes(categories).filter((c) => c.trim());
  if (pinnedLayout && given.filter((c) => tileCode(c) in pinnedLayout).length * 2 >= given.length) return pinnedLayout;
  return named(detectLayout(given)) ?? pinnedLayout;
}

/** The name of the grid a tile map draws ("us", "eu", "europe", "world"), which can differ from its `map`; undefined for none. */
export function tilemapGrid(cfg: ChartConfig): string | undefined {
  const cats: unknown = cfg.data?.categories;
  const layout = Array.isArray(cats) ? resolveTileLayout(plainParts(cfg).map, cats) : undefined;
  return Object.keys(TILE_LAYOUTS).find((name) => TILE_LAYOUTS[name] === layout);
}

/**
 * The categories of a tile map that name no tile of the grid it draws, so are left out of it without a mark: a typo, a
 * code of another map, a country by its name. Blank ones are no category. Empty when none are, or when no grid was
 * found at all (the chart says so itself, in place of the tiles).
 */
export function tilemapUnmatched(cfg: ChartConfig): string[] {
  const cats: unknown = cfg.kind === "tilemap" ? cfg.data?.categories : null;
  if (!Array.isArray(cats)) return [];
  const names = asCodes(cats);
  const layout = resolveTileLayout(plainParts(cfg).map, cats);
  return layout ? names.filter((c) => c.trim() && !(tileCode(c) in layout)) : [];
}

/**
 * The categories that have a tile of their own on the grid, by index: of each region the last with a value (the tile
 * shows its mini bars: a value in any series), or the last. Undefined with no grid.
 */
export function tileCategories(cfg: ChartConfig): number[] | undefined {
  const cats: unknown = cfg.data?.categories;
  if (!Array.isArray(cats)) return undefined;
  const codes = asCodes(cats).map(tileCode);
  const layout = resolveTileLayout(cfg.map, cats);
  if (!layout) return undefined;
  const rows = (cfg.data.series ?? []).slice(0, cfg.tilemap?.glyph === "bars" ? undefined : 1);
  const has = (i: number) => rows.some((s) => s?.values?.[i] != null);
  const shown = new Map<string, number>();
  codes.forEach((code, i) => {
    if (code in layout && (has(i) || !has(shown.get(code) ?? i))) shown.set(code, i);
  });
  return [...shown.values()].sort((a, b) => a - b);
}

/** The regions a tile map is given more than once: a tile has room for one value, so the others are not drawn. */
export function tilemapRepeated(cfg: ChartConfig): string[] {
  const drawn = cfg.kind === "tilemap" ? tileCategories(cfg) : undefined;
  if (!drawn) return [];
  const times = new Map<string, number>();
  const codes = cfg.data.categories.map((c) => tileCode(String(c)));
  for (const code of codes) times.set(code, (times.get(code) ?? 0) + 1);
  return drawn.map((i) => codes[i]).filter((code) => times.get(code)! > 1);
}
