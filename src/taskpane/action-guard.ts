import type { InsertPhase } from "../render/powerpoint";
import { trace } from "../core/trace";
import { errorText, isStopped, isStopRequested, resetStop } from "../render/powerpoint";
import { focusedOrLastFocused, focusFirstUsable, focusIsLost } from "./focus";
import { hostWorkFinished, hostWorkStarted } from "./selection-watch";
import { errorLine, t } from "./i18n";
import {
  appendToNote,
  askingUser,
  markActionOutcome,
  markStopSaid,
  note,
  noteIsBusy,
  setProgress,
  showStop,
  shownError,
  startElapsed,
  stopElapsed,
  stopSaid,
} from "./status";
import { inWriteTurn, stopNote, writeInFlight } from "./write-turn";
import { takeStrayScratchSlides } from "../render/scratch-leftover";
import { addStalledHelpOnce, isOfLeftChart, sayUntouched, strayScratchSentence } from "./failed-draw";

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

/** Lead a sentence with the chart it is about, when the pane has left that chart. */
const aboutItsChart = (err: unknown, said: string): string =>
  isOfLeftChart(err) ? `${t("About the chart you edited before:")} ${said}` : said;

/** What an action threw, on the note in one sentence and in the log in full. An automatic push has no button to be known by, so it is named. */
export function sayFailure(err: unknown, action: string, ms: number): void {
  // The user's own stop is not a failure: "Failed: Stopped." reads like the add-in broke.
  if (isStopped(err)) {
    trace("pane", "action stopped", { action, ms });
    note(aboutItsChart(err, stopNote(err)), "err");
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
      ms,
      error: errorText(err),
      ...(stack ? { stack } : {}),
    });
    // `errorText`, not err.message: a RichApi.Error's message is generic and the useful part is in code and
    // debugInfo. A failure from PowerPoint not answering ends with what helps, once.
    addStalledHelpOnce(err);
    sayUntouched(err);
    const error = { error: errorLine(err) };
    if (action !== "auto-update") note(aboutItsChart(err, t("Failed: {error}", error)), "err");
    else if (isOfLeftChart(err)) note("Auto-update of the chart you edited before failed: {error}", "err", error);
    else note("Auto-update failed: {error}", "err", error);
  }
}

const WAITS_FOR_ACTION = "Waiting for the action before this one to finish.";
const WAITS_FOR_ANSWER = "Answer the question below first. This action starts after it.";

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
  /** What the last action in line ended on that said an earlier one's error again: its whole note, and the errors in it without the lead. */
  let carried: { note?: string; errors: string } | undefined;

  const guard = <P = undefined>(fn: (pressed: P) => Promise<void>, atPress?: () => P, readsOnly = false) =>
    async function (this: unknown, ev?: Event) {
      const clicked = ev?.currentTarget as HTMLButtonElement | undefined;
      // Every host action in the pane comes through here, so this is the one place that can log them all.
      const action = clicked?.id ?? "action";
      const startedAt = Date.now();
      const pressed = atPress?.() as P;
      trace("pane", "action started", { action });
      const waits = !readsOnly && writeInFlight();
      const lock: HTMLButtonElement[] = [];
      const lockButtons = () => {
        for (const b of [insertBtn, clicked]) {
          if (!b || b.disabled) continue;
          b.disabled = true;
          if (!lock.includes(b)) lock.push(b);
        }
      };
      // Who held focus when the action began: a button that is disabled for the run loses it to the page.
      const focusedAtStart = document.activeElement as HTMLElement | null;
      lockButtons();
      // Before the first await: background listeners must see the host as busy from the instant the action begins.
      hostWorkStarted();
      if (waits) note(askingUser() ? WAITS_FOR_ANSWER : WAITS_FOR_ACTION, "busy");
      else note("Working…", "busy");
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
      // The action from the moment it has its turn to its last word, so the next in line starts on a pane this one is done with.
      const act = async () => {
        // The error the action before this one ended on: this one's notes write over it, so it is said again at the end.
        let errorBefore: string | undefined;
        try {
          if (waits && !isStopRequested()) {
            // The one before has given Insert back, and its result stands on the note.
            lockButtons();
            errorBefore = shownError();
            if (carried && errorBefore === carried.note) errorBefore = carried.errors;
            note("Working…", "busy");
            setProgress("busy");
          }
          // One that waited and finds a Stop pressed meanwhile never starts: the Stop is said below.
          if (!isStopRequested()) await fn(pressed);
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
          sayFailure(err, action, Date.now() - startedAt);
        } finally {
          // A blank slide the add-in drew on and could not remove is said beside the action's own result or error.
          const stray = takeStrayScratchSlides();
          if (stray) appendToNote(strayScratchSentence(stray), "err");
          if (errorBefore) {
            const errors = [errorBefore, shownError()].filter(Boolean).join(" ");
            appendToNote(t("The action before it: {said}", { said: errorBefore }), "err");
            carried = { note: shownError(), errors };
          }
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
          // A keyboard user whose focus fell to the page from a button this action locked is put back on it, now live. Focus that
          // fell from another button since (an action waiting its turn) is that action's to give back.
          const last = focusedOrLastFocused();
          if (focusIsLost() && (lock.some((b) => b === last) || document.activeElement?.id === "status-stop"))
            focusFirstUsable([last, focusedAtStart, insertBtn]);
          markActionOutcome();
        }
      };
      try {
        await (readsOnly ? act() : inWriteTurn(act));
      } finally {
        // Last, with the turn given back: this releases the selection watcher, which must not be let loose while `act` touches the pane.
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
