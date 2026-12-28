import { drawsNoMarks, type Scene } from "./scene";
import type { ChartConfig, ChartKind } from "./types";

/**
 * The rows a kind draws its marks from by their name, where a table of other names has none of them; they are not guessed from other
 * names. (A gantt's are judged by the scripts, which know more of its rows.)
 */
const NAMED_ROWS: Partial<Record<ChartKind, readonly string[]>> = {
  scatter: ["X", "Y"],
  bubble: ["X", "Y", "Size"],
  candlestick: ["Open", "High", "Low", "Close"],
};

/** The rows this kind of chart reads by name that the config does not have. */
export function rowsMissing(cfg: ChartConfig): string[] {
  const names = new Set(
    (Array.isArray(cfg.data?.series) ? cfg.data.series : []).map((s) =>
      String(s?.name ?? "")
        .trim()
        .toLowerCase(),
    ),
  );
  return (NAMED_ROWS[cfg.kind] ?? []).filter((row) => !names.has(row.toLowerCase()));
}

/** Why a chart draws no mark, where the names of its rows say: no X and Y, or neither a High with a Low nor an Open with a Close. */
export function noMarksReason(cfg: ChartConfig): "needs-xy-rows" | "needs-price-rows" | null {
  const missing = rowsMissing(cfg);
  const lacks = (...rows: string[]) => rows.some((r) => missing.includes(r));
  if (cfg.kind === "candlestick") return lacks("High", "Low") && lacks("Open", "Close") ? "needs-price-rows" : null;
  return lacks("X", "Y") ? "needs-xy-rows" : null;
}

/** Whether a chart draws no mark: `drawsNoMarks`, and a candlestick chart without its rows, which keeps the names of its periods. */
export const drawsNothing = (scene: Scene, cfg: ChartConfig): boolean =>
  drawsNoMarks(scene) || noMarksReason(cfg) === "needs-price-rows";
