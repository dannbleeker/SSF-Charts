import { isPowerPointHost } from "../render/powerpoint";
import { $ } from "./dom";
import { swapStandingNote } from "./status";
import { state } from "./pane-state";
import { writeInFlight } from "./write-turn";

/**
 * Auto-update: push edits to the slide shortly after each change. The write is injected (`setAutoUpdatePush`) because it is the
 * pane's Update action, which sits above this module: importing it would close a cycle through the preview.
 */

/** The Update action the timer fires; set once at boot by whoever owns the insert flow. */
let pushUpdate: () => Promise<unknown> = () => Promise.resolve();

export function setAutoUpdatePush(push: () => Promise<unknown>): void {
  pushUpdate = push;
}

/**
 * Pending auto-update push. Declared up here because the boot render calls maybeAutoUpdate() before the wiring below runs, and a
 * `let` further down would be in its dead zone.
 */
let autoUpdateTimer: ReturnType<typeof setTimeout> | undefined;

/** Cancel the pending push. `autoUpdateTimer` is undefined exactly when nothing is armed (`autoUpdateArmed`), so every cancel goes through here. */
export function cancelAutoUpdate(): void {
  clearTimeout(autoUpdateTimer);
  autoUpdateTimer = undefined;
}

export function maybeAutoUpdate() {
  // Cancel any pending push BEFORE the guard: it returns early once the edit target is gone (loading another chart does that), and a
  // timer still armed against the previous chart would fire `runInsert`'s new-chart branch and drop a chart nobody asked for.
  cancelAutoUpdate();
  const on = ($("auto-update") as HTMLInputElement | null)?.checked;
  if (!on || !state.editTarget || !isPowerPointHost()) return;
  autoUpdateTimer = setTimeout(() => {
    autoUpdateTimer = undefined; // fired: nothing is armed now unless this re-arms
    // THE TARGET CAN HAVE GONE SINCE THIS WAS ARMED: a running write ends by clearing the target (slide swap, duplicate, a chart it
    // lost track of, Insert as new) without touching this timer, and `runInsert` would then put an unrequested chart on the slide.
    // The clear at the top of this function covers only the routes that call it.
    if (!state.editTarget) return;
    // Never two writes to the same chart at once. This timer bypasses `guard()`, so it does not see the disabled buttons, and one
    // resilient update can take tens of seconds: a second update against the same stale target could report "that chart is no
    // longer on the slide" about a chart just written fine. Re-arm rather than drop, so the edit waits its turn. Any write counts, not
    // only an Update: Same Scale and Explode rewrite the very chart this would push to.
    if (writeInFlight()) {
      maybeAutoUpdate();
      return;
    }
    // No catch here: the injected push (`setAutoUpdatePush`, in `app.ts`) reports its own failure, named as an auto-update because
    // no clicked control exists to attribute it to, so what is handed over never rejects. A stop stays silent unless it took the chart
    // with it (`stopNote`), as in `guard`.
    void pushUpdate();
  }, 900);
}

/** Push without waiting for the timer: the pane is about to let go of the chart. The push reads the chart before it first waits. */
export function pushNow(): void {
  cancelAutoUpdate();
  if (isPowerPointHost()) void pushUpdate();
}

/** Whether a push is armed right now: `autoUpdateTimer` is undefined exactly when nothing is (see `autoUpdateOnItsWay`). */
export const autoUpdateArmed = (): boolean => autoUpdateTimer !== undefined;

// Unticking cancels an armed push; ticking on its own pushes nothing until the next edit.
export function wireAutoUpdateToggle(): void {
  $("auto-update").addEventListener("change", () => {
    if (!($("auto-update") as HTMLInputElement).checked) cancelAutoUpdate();
    swapStandingNote();
  });
}
