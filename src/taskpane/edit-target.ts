import type { EditTarget } from "../render/powerpoint";
import { clampDim, DEFAULT_SIZE } from "../core/chart";
import type { ChartConfig } from "../core/types";
import { afterWrite, retargetHeld, teachHeld, type ChartSize, type WrittenFields } from "./history";
import { drawPreview, renderActionState } from "./preview";
import { writeBox } from "./number-box-values";
import { sameChart, state } from "./pane-state";
import { selectionFollows, selectionIs, selectedIs } from "./selection-banner";
import { dropChartLoadedNote } from "./status";
import { writeInFlight } from "./write-turn";

/**
 * Which chart on the slide the pane is bound to (`state.editTarget`), and the small moves every write path makes on it: compare,
 * check the pane still holds what a write began with, let go of it, and adopt the size the slide kept.
 */

/**
 * Whether the pane still holds what an action began with: that chart, or, for an action that began with none, no chart. An action
 * that awaits the host cannot assume the pane stayed where it was: an update takes seconds to tens of seconds on the web, nothing
 * locks "Edit selected chart" or the banner's button meanwhile, and `withSlideDeselected` has moved the user's view. So an action
 * reads its target BEFORE its first await and asks this before writing the pane's target back.
 */
export function paneStillHolds(began: EditTarget | null): boolean {
  return began ? sameChart(state.editTarget, began) : state.editTarget === null;
}

/** The charts that presses waiting for their turn are about; each goes on with what the writes before it make of that chart. */
const awaited = new Set<PressedOn>();

/**
 * A chart a waiting press is about: `target` follows the writes ahead of it, and is null when one of them loses the chart. `config`
 * is the chart as the pane held it at the press, for a press that writes it, and learns what those writes changed of it.
 */
export interface PressedOn {
  target: EditTarget | null;
  config?: ChartConfig;
}

/** Follow a chart from a press that may wait. */
export function followPressed<T extends PressedOn>(held: T): T {
  // With no write in flight nothing waits, so what an earlier press left here is spent.
  if (!writeInFlight()) awaited.clear();
  awaited.add(held);
  return held;
}

/** The size a chart's config is drawn at. */
export const drawnSize = ({ width, height }: ChartConfig): ChartSize => ({
  width: clampDim(width, DEFAULT_SIZE.width),
  height: clampDim(height, DEFAULT_SIZE.height),
});

/**
 * A write handed back a new target for the chart `from`. The undo and redo entries that hold `from` and the presses that wait for it
 * follow, whether or not the pane still shows that chart, and learn what the write changed: from `was` to `now`, and the size it kept.
 * `dropTarget` is its other half.
 */
export function followTarget(from: EditTarget, to: EditTarget, was: WrittenFields, now = was): void {
  const written = { ...now, ...to.size };
  retargetHeld(from, to);
  teachHeld(to, was, written);
  for (const held of awaited)
    if (sameChart(held.target, from)) {
      held.target = to;
      if (held.config) held.config = afterWrite(held.config, was, written);
    }
  selectionFollows(from, to);
}

/** The pane goes on with the chart it holds under the target a write handed back. */
export function holdTarget(next: EditTarget): void {
  state.editTarget = next;
  renderActionState();
}

/**
 * Let go of the edit target an action began with, if the pane still holds it. Every outcome that clears the target is a fact about
 * THAT chart: clearing whatever the pane holds instead would turn a freshly loaded chart B into "Insert into slide".
 */
export function dropTarget(began: EditTarget | null): void {
  // The chart is gone whatever the pane shows now: the undo entries that held it hold no target (see `followTarget`).
  if (began) {
    retargetHeld(began, null);
    for (const held of awaited) if (sameChart(held.target, began)) held.target = null;
    if (selectedIs(began)) selectionIs(null);
  }
  releaseTarget(began);
}

/**
 * Let the pane go of the chart an action began with, which is still on the slide: the undo entries keep it, and Undo and
 * Redo bring the pane back to it. Insert as new does this, so that the next push cannot overwrite the chart it copied.
 */
export function releaseTarget(began: EditTarget | null): void {
  if (!paneStillHolds(began)) return;
  state.editTarget = null;
  dropChartLoadedNote();
  renderActionState();
}

/**
 * Take over the size an update kept for the chart the pane is editing: an update that finds the chart stretched on the slide redraws
 * it at the person's size and says so through `EditTarget.size`. The pane's width and height are the size every later config is
 * drawn at, so left alone the next edit would redraw the chart at its first size. The renderer has written the same size into the
 * chart's config tag, so this is the pane agreeing with the slide. Drawn with `drawPreview`, not `renderPreview`: pushing it back
 * would spend an update on a chart that is already right.
 *
 * The width and the height each on its own, and only where the pane still holds what it held when the write began (`began`): one
 * typed since then is a pending edit like any other, and says nothing about the other.
 */
export function adoptKeptSize(kept: EditTarget | null | undefined, began: ChartSize): void {
  if (!kept?.size) return;
  for (const [id, side] of [
    ["chart-w", "width"],
    ["chart-h", "height"],
  ] as const) {
    if (state[side] !== began[side]) continue;
    state[side] = kept.size[side];
    writeBox(document.getElementById(id) as HTMLInputElement | null, String(began[side]), String(state[side]));
  }
  drawPreview();
}
