import { drawsNoMarks, type Scene } from "./scene";
import type { ChartConfig, ChartKind } from "./types";

/**
 * The rows a kind draws its marks from by their name, where a table of other names has none of them; they are not guessed from other
 * names. (A gantt draws from either of two sets, so it is asked apart: `ganttRowsMissing`.)
 */
const NAMED_ROWS: Partial<Record<ChartKind, readonly string[]>> = {
  scatter: ["X", "Y"],
  bubble: ["X", "Y", "Size"],
  candlestick: ["Open", "High", "Low", "Close"],
};

/** The names of the chart's rows as they are compared: trimmed, in small letters. */
const rowNames = (cfg: ChartConfig): string[] =>
  (Array.isArray(cfg.data?.series) ? cfg.data.series : []).map((s) =>
    String(s?.name ?? "")
      .trim()
      .toLowerCase(),
  );

/** The rows this kind of chart reads by name that the config does not have. */
export function rowsMissing(cfg: ChartConfig): string[] {
  const names = new Set(rowNames(cfg));
  return (NAMED_ROWS[cfg.kind] ?? []).filter((row) => !names.has(row.toLowerCase()));
}

/** Whether a gantt has no pair of rows a bar runs between, planned or actual, and no row of milestones: its grid is then empty. */
function ganttRowsMissing(cfg: ChartConfig): boolean {
  const names = rowNames(cfg);
  const has = (row: RegExp) => names.some((n) => row.test(n));
  return !(
    has(/^milestone$/) ||
    (has(/^start$/) && has(/^end$/)) ||
    (has(/^baseline\s*start$/) && has(/^baseline\s*end$/))
  );
}

export type NoMarksReason = "needs-xy-rows" | "needs-price-rows" | "needs-task-rows";

/** Why a chart draws no mark, where the names of its rows say: no X and Y, neither a High with a Low nor an Open with a Close, or no Start and End. */
export function noMarksReason(cfg: ChartConfig): NoMarksReason | null {
  if (cfg.kind === "gantt") return ganttRowsMissing(cfg) ? "needs-task-rows" : null;
  const missing = rowsMissing(cfg);
  const lacks = (...rows: string[]) => rows.some((r) => missing.includes(r));
  if (cfg.kind === "candlestick") return lacks("High", "Low") && lacks("Open", "Close") ? "needs-price-rows" : null;
  return lacks("X", "Y") ? "needs-xy-rows" : null;
}

/**
 * Whether a chart draws no mark: `drawsNoMarks`, and a candlestick chart or a gantt without its rows, which keeps the names of its
 * periods or tasks.
 */
export function drawsNothing(scene: Scene, cfg: ChartConfig): boolean {
  const why = noMarksReason(cfg);
  return drawsNoMarks(scene) || why === "needs-price-rows" || why === "needs-task-rows";
}
