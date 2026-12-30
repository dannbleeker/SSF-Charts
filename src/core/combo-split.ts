import type { Series } from "./types";

/** Drawn over the columns rather than as one: a line, or bare markers. */
const isOverlay = (s: Pick<Series, "type">) => s.type === "line" || s.type === "marker";

/** Which series are lines and which columns: `type: "line"` (or `"marker"`) makes a line; if none is marked, the last series does. */
export function splitComboSeries<S extends Pick<Series, "type">>(all: S[]): { lines: S[]; cols: S[] } {
  const marked = all.some(isOverlay);
  const nSeries = all.length;
  // Unmarked combo: the last series is the line, the rest are columns. A lone series is a plain column, not both a
  // column and a line (which would double-render it).
  const lines = marked ? all.filter(isOverlay) : nSeries > 1 ? all.slice(-1) : [];
  const cols = marked ? all.filter((s) => !isOverlay(s)) : nSeries > 1 ? all.slice(0, nSeries - 1) : all;
  return { lines, cols };
}
