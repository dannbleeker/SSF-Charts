import type { InsertPhase } from "../render/powerpoint";
import { trace } from "../core/trace";
import { errorText, isStopped, isStopRequested, resetStop } from "../render/powerpoint";
import { focusFirstUsable, focusIsLost } from "./focus";
import { hostWorkFinished, hostWorkStarted } from "./selection-watch";
import { errorLine, t } from "./i18n";
import {
  appendToNote,
  markActionOutcome,
  markStopSaid,
  note,
  noteIsBusy,
  setProgress,
  showStop,
  startElapsed,
  stopElapsed,
  stopSaid,
} from "./status";
import { inWriteTurn, stopNote } from "./write-turn";
import { takeStrayScratchSlides } from "../render/scratch-leftover";
import { addStalledHelpOnce, sayUntouched, strayScratchSentence } from "./failed-draw";

/**
 * `guard`: the wrapper every PowerPoint-touching button goes through. It posts the busy note, locks the buttons out,
 * owns the Stop button and the elapsed clock, and turns whatever the action throws into one sentence.
 */

/**
 * Disable a button and mean it, from inside a guarded action: `guard()` re-enables exactly the buttons it disabled
 * before the handler ran, so a handler that disables its own button would otherwise be undone by the `finally`.
 */
export function keepDisabled(btn: HTMLButtonElement): void {
  btn.disabled = true;
  btn.dataset.keepDisabled = "1";
}

/**
 * Run a host action with a busy note, and lock out re-entry while it runs. Both the clicked button and the primary
 * Insert button go dead: the clicked one so a slow action cannot be queued twice, Insert because it acts on the same
 * deck. The clicked button comes from the event, so no call site can forget it.
 *
 * Every other host button stays live, so the action itself waits for its turn (`inWriteTurn`): taken here, for every one,
 * because a rule each handler had to remember was the one the later handlers forgot. An action must therefore not take a
 * turn of its own. What it has to know from the moment of the PRESS (the wait can be long) it reads in `atPress`.
 * `readsOnly` is for the one that changes nothing on the slide: a chart can be picked up to edit while another is drawn.
 */
export function createGuard(insertBtn: HTMLButtonElement) {
  /**
   * How many guarded actions are in flight. `guard` owns three pieces of state that are module-wide (the stop flag, the
   * elapsed interval, the Stop button), and many controls stay enabled during a slow action, so a second action's
   * bookkeeping can run over the first's: its `resetStop()` on entry would clear a Stop the user just pressed, and its
   * `finally` would hide Stop and clear the elapsed interval (the only carrier of the `SILENT_RUN_MS` watchdog) while
   * the first is still running.
   *
   * So the outermost action owns all three and a nested one leaves them alone. Not per-action stop tokens:
   * `isStopRequested()` is asked from many places in `src/render/`. A pending stop therefore also cancels a
   * concurrently started action, which is the safe direction.
   */
  let actionsInFlight = 0;

  const guard = <P = undefined>(fn: (pressed: P) => Promise<void>, atPress?: () => P, readsOnly = false) =>
    async function (this: unknown, ev?: Event) {
      const clicked = ev?.currentTarget as HTMLButtonElement | undefined;
      // Every host action in the pane comes through here, so this is the one place that can log them all.
      const action = clicked?.id ?? "action";
      const startedAt = Date.now();
      const pressed = atPress?.() as P;
      trace("pane", "action started", { action });
      const lock = [insertBtn, clicked].filter((b): b is HTMLButtonElement => !!b && !b.disabled);
      // Who held focus when the action began: a button that is disabled for the run loses it to the page.
      const focusedAtStart = document.activeElement as HTMLElement | null;
      for (const b of lock) b.disabled = true;
      // Before the first await: background listeners must see the host as busy from the instant the action begins.
      hostWorkStarted();
      note("Working…", "busy");
      setProgress("busy");
      // Owns the stop flag, the elapsed timer and the Stop button, unless another action is already inside `guard`.
      const owns = actionsInFlight === 0;
      actionsInFlight++;
      if (owns) {
        startElapsed();
        // Clear a stop left by the previous action, which would otherwise cancel this one at its first batch. Only the
        // previous: clearing while another action runs would throw away a Stop the user just pressed.
        resetStop();
        showStop(true);
      }
      try {
        // One that waited and finds a Stop pressed meanwhile never starts: the Stop is said below.
        const run = async () => (isStopRequested() ? undefined : fn(pressed));
        await (readsOnly ? run() : inWriteTurn(run));
        trace("pane", "action finished", { action, ms: Date.now() - startedAt });
        // A stopped action that ended tidily (returned early rather than threw) still has to say it stopped.
        if (isStopRequested()) {
          // A note the action posted about its own outcome stays, with the Stop after it; a busy note is replaced. A
          // Stop already on the note is not said again: a second action queued behind a long Update returns early on
          // the same flag, and its sentence would contradict the first's.
          if (!stopSaid) {
            if (!noteIsBusy()) appendToNote(stopNote(), "err");
            else note(stopNote(), "err");
            markStopSaid();
          }
        } else if (noteIsBusy() && actionsInFlight === 1) {
          // Still on a busy note, so no one has closed the run out (see `noteIsBusy`). "Done." is a claim about the
          // pane, so only the last action in flight posts it, whichever began first.
          note("Done.", "ok");
        }
      } catch (err) {
        // The user's own stop is not a failure: "Failed: Stopped." reads like the add-in broke.
        if (isStopped(err)) {
          trace("pane", "action stopped", { action, ms: Date.now() - startedAt });
          note(stopNote(err), "err");
          markStopSaid();
        } else {
          // The stack, for a fault in our own code: a host refusal names itself through `errorText`, but our own
          // `TypeError` says only what it tripped over. Recorded only for a native `Error` with a stack, the first few
          // frames, capped to what a crash log carries (a RichApi.Error's stack is Office.js plumbing).
          const stack =
            err instanceof Error && typeof err.stack === "string"
              ? err.stack.split("\n").slice(0, 6).join(" | ").slice(0, 600)
              : null;
          trace("pane", "action failed", {
            action,
            ms: Date.now() - startedAt,
            error: errorText(err),
            ...(stack ? { stack } : {}),
          });
          // `errorText`, not err.message: a RichApi.Error's message is generic and the useful part is in code and
          // debugInfo. A failure from PowerPoint not answering ends with what helps, once.
          addStalledHelpOnce(err);
          sayUntouched(err);
          note("Failed: {error}", "err", { error: errorLine(err) });
        }
      } finally {
        // A blank slide the add-in drew on and could not remove is said beside the action's own result or error.
        const stray = takeStrayScratchSlides();
        if (stray) appendToNote(strayScratchSentence(stray), "err");
        actionsInFlight = Math.max(0, actionsInFlight - 1);
        /**
         * The last one out turns off the lights. Gating on `owns` is right only while actions finish in the order they
         * started; reading the count after the decrement is order-independent.
         */
        if (actionsInFlight === 0) {
          stopElapsed();
          showStop(false);
          resetStop();
        }
        // Only re-enable what this call disabled, never a button other state means to keep dead. `lock` was captured
        // before `fn()`, so a button the handler disabled itself is still in it; `keepDisabled` is how a handler says so.
        for (const b of lock) {
          if (b.dataset.keepDisabled) {
            delete b.dataset.keepDisabled;
            continue;
          }
          b.disabled = false;
        }
        // A keyboard user who has not moved focus since is on the page by now (the button went dead for the run): back to the button, now live.
        if (focusIsLost() && (lock.some((b) => b === focusedAtStart) || document.activeElement?.id === "status-stop"))
          focusFirstUsable([focusedAtStart, insertBtn]);
        markActionOutcome();
        // Last: this releases the selection watcher, which must not be let loose while the lines above touch the pane.
        hostWorkFinished();
      }
    };

  return guard;
}
/**
 * Say which host phase we are in. A stalled Office.js sync never throws, it never settles, so naming the phase makes
 * a stall legible: whatever it says last is where it stopped.
 */
export function phaseNote(phase: InsertPhase, detail?: string) {
  const said: Record<InsertPhase, string> = {
    context: "opening PowerPoint…",
    queue: "building shapes…",
    commit: "sending to PowerPoint…",
    group: "grouping…",
    done: "done",
  };
  // The phase word is a catalogue key; the detail (a dynamic id) trails untranslated.
  note("Working… {phase}", "busy", { phase: t(said[phase]) + (detail ? ` (${detail})` : "") });
}

/** What `createGuard` hands back: wrap an async click handler so it runs as a guarded host action. */
export type Guard = ReturnType<typeof createGuard>;
