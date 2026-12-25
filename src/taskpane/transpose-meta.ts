import type { AppState } from "./pane-state";

/**
 * What the pane keeps beside the sheet (series colours, combo type, pattern,
 * per-point colours, fractional Gantt days) across a ⇄ Transpose.
 *
 * Transpose swaps series and categories, and used to throw all of it away ("no
 * positional mapping survives"), so two transposes, or one and its undo-by-hand,
 * lost every colour and every half-day on a Gantt bar. Part of it does map:
 *
 *  - `colors` and `days` are per CELL (series by category), so they swap with the
 *    cells: the value at (sheet row r, category j) is now at (series j, category
 *    r - 1). The rows are the SHEET's: a "100%=" or "X extent" row and a blank stack
 *    separator take a category of the swapped sheet and are no series, so a series
 *    index is not a row number (`rows` says which rows are series, before and after).
 *  - A series' own colour, type, pattern and scenario describe a whole ROW, which
 *    after the swap is a whole COLUMN, and a column has nowhere to keep them. They
 *    are parked on every new series as `carry`, indexed by the new category, and
 *    given back when the sheet is transposed again. `carry` is spliced with the
 *    columns like `colors`, so a column added or removed meanwhile does not
 *    misplace it.
 *  - A waterfall's opening-total mark belongs to the first CATEGORY, which after the
 *    swap is the first series: it waits on that series' meta (`opening`) and goes
 *    back to the first column when the sheet is transposed again, but only if that
 *    series is still the one in the first row. The swapped sheet itself carries
 *    none: its first column is not an opening total.
 *
 * Transposing twice therefore gives back exactly what there was; transposing
 * once shows no stale colour on a series that is now something else.
 */

type Meta = NonNullable<AppState["seriesMeta"][number]>;
type Level = NonNullable<Meta["carry"]>[number];

const some = (list: unknown[]): boolean => list.some((v) => v != null);

/** Which sheet rows are series rows (`seriesRows`), before the swap (`from`) and after it (`to`). */
export interface TransposeRows {
  from: boolean[];
  to: boolean[];
}

export function transposeSideChannels(
  colors: AppState["seriesColors"],
  metas: AppState["seriesMeta"],
  nSeries: number,
  nCats: number,
  rows?: TransposeRows,
  /** Whether the sheet being swapped holds the opening-total mark of its first category. */
  opening = false,
): Pick<AppState, "seriesColors" | "seriesMeta"> & { opening: boolean } {
  // Without the sheet's rows every row is a series, in order: the sheet of a plain table.
  const from = rows?.from ?? [false, ...Array.from({ length: nSeries }, () => true)];
  const to = rows?.to ?? [false, ...Array.from({ length: nCats }, () => true)];
  // The sheet row of every OLD series, and the series of every old row.
  const oldRows = from.flatMap((is, r) => (is ? [r] : []));
  const seriesOfRow = new Map(oldRows.map((r, i) => [r, i]));
  const width = Math.max(0, from.length - 1);
  // The series level of every OLD series, to be parked on the new orientation, by the new category (the old row less one).
  const parked: Level[] = Array.from({ length: width }, () => null);
  let any = false;
  for (let i = 0; i < nSeries; i++) {
    const m = metas[i];
    const level = { color: colors[i], type: m?.type, pattern: m?.pattern, scenario: m?.scenario };
    if (!Object.values(level).some((v) => v !== undefined)) continue;
    parked[(oldRows[i] ?? i + 1) - 1] = level;
    any = true;
  }
  // What an earlier transpose parked, if any: indexed by the OLD categories, which are the new series.
  const back = metas.find((m) => Array.isArray(m?.carry))?.carry ?? [];

  const seriesColors: AppState["seriesColors"] = [];
  const seriesMeta: AppState["seriesMeta"] = [];
  let first = true;
  for (let j = 0; j < nCats; j++) {
    // A column of the old sheet with nothing in it is a blank row of the new one: no series, and no place in the lists.
    if (!to[j + 1]) continue;
    const cell = (pick: (m: Meta) => (string | number | null)[] | undefined) =>
      Array.from({ length: width }, (_, k) => {
        const i = from[k + 1] ? seriesOfRow.get(k + 1) : undefined;
        const m = i === undefined ? undefined : metas[i];
        return (m && pick(m)?.[j]) ?? null;
      });
    const cellColors = cell((m) => m.colors) as (string | null)[];
    const cellDays = cell((m) => m.days) as (number | null)[];
    const level = back[j];
    seriesColors.push(level?.color);
    const meta: Meta = {
      type: level?.type,
      pattern: level?.pattern,
      scenario: level?.scenario,
      colors: some(cellColors) ? cellColors : undefined,
      days: some(cellDays) ? cellDays : undefined,
      carry: any ? parked.map((l) => (l ? { ...l } : null)) : undefined,
      opening: first && opening ? true : undefined,
    };
    first = false;
    seriesMeta.push(Object.values(meta).some((v) => v !== undefined) ? meta : undefined);
  }
  return { seriesColors, seriesMeta, opening: metas[0]?.opening === true && oldRows[0] === 1 };
}
