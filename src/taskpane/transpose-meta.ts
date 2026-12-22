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
 *    cells: the value at (series i, category j) is now at (series j, category i).
 *  - A series' own colour, type, pattern and scenario describe a whole ROW, which
 *    after the swap is a whole COLUMN, and a column has nowhere to keep them. They
 *    are parked on every new series as `carry`, indexed by the new category, and
 *    given back when the sheet is transposed again. `carry` is spliced with the
 *    columns like `colors`, so a column added or removed meanwhile does not
 *    misplace it.
 *
 * Transposing twice therefore gives back exactly what there was; transposing
 * once shows no stale colour on a series that is now something else.
 */

type Meta = NonNullable<AppState["seriesMeta"][number]>;
type Level = NonNullable<Meta["carry"]>[number];

const some = (list: unknown[]): boolean => list.some((v) => v != null);

export function transposeSideChannels(
  colors: AppState["seriesColors"],
  metas: AppState["seriesMeta"],
  nSeries: number,
  nCats: number,
): Pick<AppState, "seriesColors" | "seriesMeta"> {
  // The series level of every OLD series, to be parked on the new orientation.
  const levels: Level[] = Array.from({ length: nSeries }, (_, i) => {
    const m = metas[i];
    const level = { color: colors[i], type: m?.type, pattern: m?.pattern, scenario: m?.scenario };
    return Object.values(level).some((v) => v !== undefined) ? level : null;
  });
  const parked = levels.some((l) => l) ? levels : undefined;
  // What an earlier transpose parked, if any: indexed by the OLD categories, which are the new series.
  const back = metas.find((m) => Array.isArray(m?.carry))?.carry ?? [];

  const seriesColors: AppState["seriesColors"] = [];
  const seriesMeta: AppState["seriesMeta"] = [];
  for (let j = 0; j < nCats; j++) {
    const cellColors = Array.from({ length: nSeries }, (_, i) => metas[i]?.colors?.[j] ?? null);
    const cellDays = Array.from({ length: nSeries }, (_, i) => metas[i]?.days?.[j] ?? null);
    const level = back[j];
    seriesColors.push(level?.color);
    const meta: Meta = {
      type: level?.type,
      pattern: level?.pattern,
      scenario: level?.scenario,
      colors: some(cellColors) ? cellColors : undefined,
      days: some(cellDays) ? cellDays : undefined,
      carry: parked ? parked.map((l) => (l ? { ...l } : null)) : undefined,
    };
    seriesMeta.push(Object.values(meta).some((v) => v !== undefined) ? meta : undefined);
  }
  return { seriesColors, seriesMeta };
}
