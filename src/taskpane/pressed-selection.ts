import { listChartsInSelection, loadChartFromTarget } from "../render/powerpoint";
import type { EditTarget } from "../render/powerpoint";
import { followPressed } from "./edit-target";
import { writeInFlight } from "./write-turn";

type SelectedCharts = Awaited<ReturnType<typeof listChartsInSelection>>["charts"];

/** What an action says when a chart it was pressed on is lost. */
export const PRESSED_CHART_LOST =
  "A chart you had selected could not be found again when its turn came, so nothing was changed. Select what you want and press the button again.";

/** What was selected when a button was pressed that works on the selection. */
export interface PressedSelection {
  /**
   * The charts selected then as they are on the slide now, undefined where the selection of this moment is the one to read, and
   * "lost" when one of them is not to be found any more: what is selected now is something else, and nobody pressed for that.
   */
  charts(): Promise<SelectedCharts | "lost" | undefined>;
}

/**
 * The selection as the press found it, for a press that waits behind another write: the person can click another chart
 * meanwhile, and the action is about the one it was pressed on. Read beside the write ahead, whose redraw may have moved the
 * view away; a read that finds no chart then, and a press that does not wait, leave it to the selection at the action's turn.
 */
export function selectionAtPress(): PressedSelection {
  if (!writeInFlight()) return { charts: async () => undefined };
  const read = listChartsInSelection().then(
    (found) =>
      found.overBudget || found.nested
        ? []
        : found.charts.map((c) => followPressed({ target: c.target as EditTarget | null })),
    () => [],
  );
  return {
    async charts() {
      const now: SelectedCharts = [];
      for (const held of await read) {
        // Read again by its id and draw nonce: the write ahead may have changed it, or taken it away.
        const chart = held.target && (await loadChartFromTarget(held.target));
        if (!chart) return "lost";
        now.push(chart);
      }
      return now.length ? now : undefined;
    },
  };
}
