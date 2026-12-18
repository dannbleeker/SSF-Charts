import { isPowerPointHost } from "../render/powerpoint";
import { $ } from "./dom";
import { state } from "./pane-state";
import { writeInFlight } from "./write-turn";

/**
 * Auto-update: push edits to the slide shortly after each change.
 *
 * The timer is module state and a single instance. The write itself is injected
 * (`setAutoUpdatePush`) because it is the pane's Update action, which sits above
 * this module — importing it here would close a cycle through the preview.
 */

/** The Update action the timer fires; set once at boot by whoever owns the insert flow. */
let pushUpdate: () => Promise<unknown> = () => Promise.resolve();

export function setAutoUpdatePush(push: () => Promise<unknown>): void {
  pushUpdate = push;
}

/**
 * Pending auto-update push. Declared up here because the boot render calls
 * maybeAutoUpdate() long before the wiring below runs, and that now clears the
 * timer before its guard — a `let` further down would be in its dead zone.
 */
let autoUpdateTimer: ReturnType<typeof setTimeout> | undefined;

/**
 * Cancel the pending push, and say so: `autoUpdateTimer` is undefined exactly when
 * nothing is armed, which is how Explode's note knows whether an edit is really on
 * its way (see `runExplode`). Every cancel goes through here for that reason.
 */
export function cancelAutoUpdate(): void {
  clearTimeout(autoUpdateTimer);
  autoUpdateTimer = undefined;
}

export function maybeAutoUpdate() {
  // Cancel any pending push BEFORE the guard. The guard returns early once the
  // edit target is gone — which is exactly what loading another chart does — and
  // a timer still armed against the previous one would go on to fire. doInsert
  // then finds no edit target, takes its new-chart branch, and drops a chart
  // nobody asked for onto the slide.
  cancelAutoUpdate();
  const on = ($("auto-update") as HTMLInputElement | null)?.checked;
  if (!on || !state.editTarget || !isPowerPointHost()) return;
  autoUpdateTimer = setTimeout(() => {
    autoUpdateTimer = undefined; // fired: nothing is armed now unless this re-arms
    // THE TARGET CAN HAVE GONE SINCE THIS WAS ARMED, and arming is the only
    // place it was ever asked. A write that is running when an edit lands ends
    // by clearing the target — a slide swap, a duplicate, a chart it lost track
    // of, one that is gone, and every Insert as new — and none of them touch
    // this timer, so it fired into a pane with nothing to update. `doInsert`
    // then took its new-chart branch and put a chart on the slide that nobody
    // asked for, over the note that was explaining what the write had done.
    // The clear at the top of this function only covers the routes that call it.
    if (!state.editTarget) return;
    // Never two writes to the same chart at once. This timer bypasses
    // `guard()`, so it does not see the disabled buttons a click would — and
    // one resilient update can now legitimately take tens of seconds (a 45s
    // stall, then a slide swap, then a bounded raster). A user who keeps
    // editing through that could start a second update against the SAME stale
    // edit target; whichever finished last won, and if that was the one
    // started from the already-superseded target it reported "that chart is
    // no longer on the slide" about a chart that had just been written fine.
    //
    // Re-arm rather than drop: the edit still needs to reach the slide, it
    // just has to wait its turn. Any write counts, not only an Update — Same
    // Scale and Explode rewrite the very chart this would push to.
    if (writeInFlight()) {
      maybeAutoUpdate();
      return;
    }
    /**
     * A FAILED AUTO-UPDATE HAS TO SAY SO. This swallowed it whole.
     *
     * Every other write path in the pane runs inside `guard()`, whose catch is
     * what turns a thrown update into `note("Failed: {error}", "err")`. The
     * auto-update timer is the one that does not, and it discarded the
     * rejection into an empty catch — so nothing reported it, and nothing else
     * was going to.
     *
     * That matters more here than anywhere else, because `updateChartResilient`
     * only throws AFTER its destructive first act: layer 1 deletes the old
     * chart and `deleteShapesById` sweeps the wreckage, and if the slide swap
     * and the picture fallback both fail as well, it rethrows. The visible
     * outcome was a chart vanishing from the slide with the pane saying nothing
     * at all — to a user who had pressed no button and had no reason to look.
     *
     * Named rather than borrowing "Failed: {error}", because there is no
     * clicked control to attribute it to and the user needs to know WHICH thing
     * failed. A stop is the user's own doing and stays silent, exactly as in
     * `guard` — unless it took the chart with it, which `guard` says and so
     * does this: see `stopNote`.
     *
     * The catch is on the injected push, in `app.ts` (`setAutoUpdatePush`), so
     * what is handed over never rejects.
     */
    void pushUpdate();
  }, 900);
}

/**
 * Whether a push is armed right now. `autoUpdateTimer` is undefined exactly when
 * nothing is — which is how Explode's note knows whether an edit is really on
 * its way (see `autoUpdateOnItsWay`).
 */
export const autoUpdateArmed = (): boolean => autoUpdateTimer !== undefined;

// Unticking has to cancel a push that is already in flight; ticking on its own
// shouldn't push anything until the next edit.
export function wireAutoUpdateToggle(): void {
  $("auto-update").addEventListener("change", () => {
    if (!($("auto-update") as HTMLInputElement).checked) cancelAutoUpdate();
  });
}
