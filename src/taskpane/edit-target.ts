import type { EditTarget } from "../render/powerpoint";
import { retargetHeld } from "./history";
import { drawPreview, renderActionState } from "./preview";
import { state } from "./pane-state";
import { CHART_LOADED_NOTE, dropNote } from "./status";

/**
 * Which chart on the slide the pane is bound to (`state.editTarget`), and the
 * small moves every write path makes on it: compare, check the pane still holds
 * what a write began with, let go of it, and adopt the size the slide kept.
 */

/**
 * Two edit targets name the same chart. BOTH halves are the identity.
 *
 * Shape ids are per slide on a real host — round 497's deck inventory holds
 * `26:PowerChart` on five different slides, and Duplicate Slide keeps every id —
 * so a shape id alone names a chart only within one slide. Every comparison of
 * "is this the chart the pane has open" went through the shape id, which made a
 * copy on another slide look like the original: the selection banner stayed
 * hidden over it, and a failed Explode of it dropped the pane's target.
 */
export function sameChart(a: EditTarget | null | undefined, b: EditTarget | null | undefined): boolean {
  return !!a && !!b && a.slideId === b.slideId && a.shapeId === b.shapeId;
}

/**
 * Whether the pane still holds what an action began with: that chart, or — for
 * an action that began with none — no chart.
 *
 * AN ACTION THAT AWAITS THE HOST CANNOT ASSUME THE PANE STAYED WHERE IT WAS. An
 * update takes seconds and up to tens of seconds on the web, nothing locks
 * "Edit selected chart" or the banner's button meanwhile, and `withSlideDeselected`
 * has by then moved the user's view to another slide — possibly one holding a
 * chart they are about to open. So an action reads the target it works on BEFORE
 * its first await, and asks this before it writes the pane's target back: the
 * write is only the action's to make while the pane still shows its chart.
 */
export function paneStillHolds(began: EditTarget | null): boolean {
  return began ? sameChart(state.editTarget, began) : state.editTarget === null;
}

/**
 * A write handed back a new target for the chart `from`: the undo and redo entries that hold `from` follow it, whether or not the
 * pane still shows that chart. Every write that replaces a chart's shape ids calls this, and `dropTarget` is its other half.
 */
export function followTarget(from: EditTarget, to: EditTarget): void {
  retargetHeld(from, to);
}

/**
 * Let go of the edit target an action began with — if the pane still holds it.
 *
 * Every outcome that clears the target says the chart it names can no longer be
 * edited from here, and that is a fact about THAT chart. Clearing whatever the
 * pane holds instead turned a freshly loaded chart B into "Insert into slide":
 * its next push put a duplicate of B on the slide instead of updating it.
 */
export function dropTarget(began: EditTarget | null): void {
  // The chart is gone whatever the pane shows now: the undo entries that held it hold no target (see `followTarget`).
  if (began) retargetHeld(began, null);
  releaseTarget(began);
}

/**
 * Let the pane go of the chart an action began with, which is still on the slide: the undo entries keep it, and Undo and
 * Redo bring the pane back to it. Insert as new does this, so that the next push cannot overwrite the chart it copied.
 */
export function releaseTarget(began: EditTarget | null): void {
  if (!paneStillHolds(began)) return;
  state.editTarget = null;
  dropNote(CHART_LOADED_NOTE);
  renderActionState();
}

/**
 * Take over the size an update kept for the chart the pane is editing.
 *
 * An update that finds the chart stretched on the slide draws it again at the
 * size the person made it and says so through `EditTarget.size` (see
 * `keepResizedSize`). The pane's width and height are the size every config it
 * builds from here on is drawn at, so left alone they would redraw the chart
 * back to the size it was first drawn at on the very next edit. The renderer has
 * written the same size into the chart's own config tag, which is why this is
 * the pane agreeing with the slide and not the pane overriding it.
 *
 * The preview is drawn at the new size WITHOUT arming auto-update
 * (`drawPreview`, not `renderPreview`): this is the pane learning what the slide
 * already shows, and pushing it back would spend an update on a chart that is
 * already right.
 */
export function adoptKeptSize(kept: EditTarget | null | undefined): void {
  if (!kept?.size) return;
  state.width = kept.size.width;
  state.height = kept.size.height;
  for (const [id, value] of [
    ["chart-w", state.width],
    ["chart-h", state.height],
  ] as const) {
    const field = document.getElementById(id) as HTMLInputElement | null;
    if (field) field.value = String(value);
  }
  drawPreview();
}
