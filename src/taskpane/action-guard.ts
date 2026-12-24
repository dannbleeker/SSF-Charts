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
import { stopNote } from "./write-turn";
import { takeStrayScratchSlides } from "../render/scratch-leftover";
import { addStalledHelpOnce, sayUntouched, strayScratchSentence } from "./failed-draw";

/**
 * `guard`: the wrapper every PowerPoint-touching button goes through. It posts
 * the busy note, locks the buttons out, owns the Stop button and the elapsed
 * clock, and turns whatever the action throws into the one sentence the user
 * reads. Built once per pane by `createGuard`, because it closes over the
 * Insert button and the count of actions in flight.
 */

/**
 * Disable a button and mean it, from inside a guarded action.
 *
 * `guard()` captures which buttons it disabled BEFORE running the handler and
 * re-enables exactly those afterwards. A handler that disables its OWN button
 * during the action is therefore undone by the very next line of the finally —
 * which is how "Clean up the last round" came back to life after emptying its
 * list, so a second press reported a clean sweep of nothing in green.
 */
export function keepDisabled(btn: HTMLButtonElement): void {
  btn.disabled = true;
  btn.dataset.keepDisabled = "1";
}

/**
 * Run a host action with a busy note, and lock out re-entry while it runs.
 *
 * Both buttons matter. The one that was CLICKED has to go dead or a slow
 * action invites a second click that queues the whole job again — "Insert
 * demo deck" is 35 slides and ~1,700 shapes, and it stayed live throughout.
 * The primary Insert button has to go dead too, since it acts on the same
 * deck. Disabling only the primary was the worst of both: the clicked
 * button re-entered freely, while Insert went dead WITHOUT looking it (the
 * CSS greys `.el-insert:disabled`, not the primary), so a stuck action read
 * as "Insert does nothing" rather than "Insert is busy".
 *
 * The clicked button comes from the event, so no call site can forget it.
 */
export function createGuard(insertBtn: HTMLButtonElement) {
  /**
   * HOW MANY GUARDED ACTIONS ARE IN FLIGHT, and why one number fixes two bugs.
   *
   * `guard` owns three pieces of state that are MODULE-WIDE while it is not:
   * the stop flag, the elapsed interval, and the Stop button. It leaves about
   * thirteen controls enabled during a slow action, so two actions sit inside
   * it at once and the second one's bookkeeping runs over the first's.
   *
   * THE STOP THE USER PRESSED WAS CLEARED AND THE CANCELLED WORK LANDED.
   * Start an insert this code prices at "the better part of a minute", press
   * Stop — the button disables and reads "Stopping…" — then touch any other
   * live control. Its `guard` calls `resetStop()` on the way in, the insert
   * reaches its next batch, asks `isStopRequested()`, is told NO, and writes
   * its chart onto the slide. Reproduced against this module with the real
   * stop functions: `stopSeen: [false] landed: 1`, against `[true] landed: 0`
   * when nothing else is clicked.
   *
   * AND THE FINALLY LIED ABOUT THE OUTCOME. It posted "Done." in green, hid
   * Stop and cleared the elapsed interval while the first action was still
   * running — and that interval is the only carrier of the `SILENT_RUN_MS`
   * watchdog, so the "PowerPoint died and the pane did not" check was disarmed
   * for the rest of the action. Measured: elapsed reads "" 2.3s in, against
   * "2s" when the second action is not clicked.
   *
   * So the OUTERMOST action owns all three and a nested one leaves them alone.
   * NOT per-action stop tokens: `isStopRequested()` is asked from eleven
   * places inside `powerpoint.ts`, and threading a token through them is a far
   * larger change than this defect needs. One consequence worth naming — a
   * pending stop DOES cancel a concurrently started action, because the flag
   * stays global. That is the safe direction: Stop stops work, and nothing
   * completes against the user's wish.
   */
  let actionsInFlight = 0;

  const guard = (fn: () => Promise<void>) =>
    async function (this: unknown, ev?: Event) {
      const clicked = ev?.currentTarget as HTMLButtonElement | undefined;
      // Every host action in the pane comes through here, so this is the one
      // place that can log them all — inserts, updates, agenda, elements,
      // same-scale, explode, the demo deck. Normal use, not just the harness.
      const action = clicked?.id ?? "action";
      const startedAt = Date.now();
      trace("pane", "action started", { action });
      const lock = [insertBtn, clicked].filter((b): b is HTMLButtonElement => !!b && !b.disabled);
      // Who held focus when the action began: a button that is disabled for the run loses it to the page.
      const focusedAtStart = document.activeElement as HTMLElement | null;
      for (const b of lock) b.disabled = true;
      // Before the first await: background listeners must see the host as
      // busy from the instant the action begins, not from its first sync.
      hostWorkStarted();
      note("Working…", "busy");
      setProgress("busy");
      // OWNS the stop flag, the elapsed timer and the Stop button — or does
      // not, because another action is already inside `guard`. See
      // `actionsInFlight`.
      const owns = actionsInFlight === 0;
      actionsInFlight++;
      if (owns) {
        startElapsed();
        // Clear any stop left by the PREVIOUS action before offering a new
        // one. A stop that survived into the next action would cancel it at
        // its first batch, and the user would never learn why. PREVIOUS, not
        // concurrent: doing this while another action is running is what
        // threw away the stop the user had just pressed.
        resetStop();
        showStop(true);
      }
      try {
        await fn();
        trace("pane", "action finished", { action, ms: Date.now() - startedAt });
        // A stopped action that ended tidily still has to SAY it stopped —
        // "Done." over work the user cancelled is the pane claiming credit
        // for something it did not do. This covers the paths that stop by
        // returning early (a deck run between items, Same Scale between
        // charts) rather than by throwing.
        if (isStopRequested()) {
          // A note the action posted about its own outcome stays, with the Stop after it: an Update whose last batch
          // had landed when Stop was pressed said "the old chart's other 66 shapes were left on the slide", and the
          // bare Stop note over it hid that. A busy note is not an outcome and is replaced, as it always was.
          //
          // A Stop already on the note is not said again: a second action queued behind a long Update returns early
          // on the same flag, and its sentence ("anything already drawn was kept") contradicted the first action's
          // ("the chart was removed and not redrawn").
          if (!stopSaid) {
            if (!noteIsBusy()) appendToNote(stopNote(), "err");
            else note(stopNote(), "err");
            markStopSaid();
          }
        } else if (noteIsBusy() && actionsInFlight === 1) {
          // Still on a busy note, so no one has closed the run out — see `noteIsBusy`. Not "did the pane settle
          // since I began": a JSON Import settling while an Insert waited on its question made the Insert believe it
          // had spoken, and it ended on "Working… done".
          // The LAST action in, because "Done." is a claim about the PANE and not about this handler: posted while
          // another action is still drawing, it says the work is finished. Whichever ends last posts it, whether or
          // not it began first (the outer one need not end last).
          note("Done.", "ok");
        }
      } catch (err) {
        // The user's own stop is not a failure, and reporting it as one
        // ("Failed: Stopped.") reads like the add-in broke.
        if (isStopped(err)) {
          trace("pane", "action stopped", { action, ms: Date.now() - startedAt });
          note(stopNote(err), "err");
          markStopSaid();
        } else {
          /**
           * THE STACK, FOR THE ONE CLASS OF FAILURE THIS TRACE CANNOT PLACE.
           *
           * A host refusal names itself — `errorText` digs the Office.js code
           * and `debugInfo` out, and the trace line before it says which call
           * was in flight. A fault in OUR OWN code says only what it tripped
           * over, and on 2026-09-02 that was `Cannot read properties of
           * undefined (reading 'answer')`: a whole round abandoned at 83s,
           * the first occurrence in 161 crash records, on a host so sick that
           * `deckSlides` was unreadable from the first line and the deck
           * refused to list its slides four times before the throw.
           *
           * It cost an afternoon and was not found. `withTimeout` rejects
           * rather than resolving empty, `withProbeContext` always returns
           * `fn(...)` or throws, and the probe that was in flight returns on
           * every path — so reading the code ruled out the three obvious
           * sites and named none. There are 49 `.answer` reads in
           * `host-probe.ts` and no way to tell which one it was.
           *
           * One frame would have. It is recorded only for a native `Error`
           * with a stack, and only the first few frames: a RichApi.Error's
           * stack is Office.js's own plumbing and says nothing, and the whole
           * record is capped at what a crash log can carry.
           *
           * NOT A FIX. The fault is still there and still unlocated; this is
           * so the next occurrence is the last one that has to be guessed at.
           */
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
          // errorText, not err.message: a RichApi.Error's message is generic
          // ("An internal error has occurred") and the useful part is in code
          // and debugInfo, which String(err) throws away.
          // Whatever failed on PowerPoint not answering ends with what helps, once: an Update, Explode, Same Scale or Edit that timed
          // out before it deleted anything has no wreckage sentence to say it.
          addStalledHelpOnce(err);
          sayUntouched(err);
          note("Failed: {error}", "err", { error: errorLine(err) });
        }
      } finally {
        // A blank slide the add-in used to look away while drawing and could not remove: said in the note of whatever action it was,
        // beside its own result or error (which it neither hides nor replaces).
        const stray = takeStrayScratchSlides();
        if (stray) appendToNote(strayScratchSentence(stray), "err");
        actionsInFlight = Math.max(0, actionsInFlight - 1);
        /**
         * THE LAST ONE OUT TURNS OFF THE LIGHTS — not the one that turned them
         * on.
         *
         * Gating this on `owns` (taken at entry) is only right while actions
         * finish in the order they started, and they need not: the outer
         * action here is a slow insert and the nested one a fast element, but
         * an insert that returned FIRST would tidy up while the element was
         * still running — hiding Stop and stopping the watchdog clock under
         * it, which is this same defect with the two swapped. Reading the
         * count after the decrement is order-independent.
         */
        if (actionsInFlight === 0) {
          stopElapsed();
          showStop(false);
          resetStop();
        }
        // Only re-enable what this call disabled — never resurrect a button
        // some other state (no host, no selection) means to keep dead.
        //
        // `lock` is captured BEFORE `fn()`, so a button the HANDLER itself
        // disabled during the action was still in it and came back to life.
        // "Clean up the last round" is the case: it empties `tidyable` and
        // disables itself on purpose, because after a partial sweep there is
        // no longer a list it trusts — and this line undid that, so a second
        // press printed a GREEN "Cleaned up — 0 slide(s) removed." over slides
        // the host had just refused. `keepDisabled` is how a handler says it
        // means it.
        for (const b of lock) {
          if (b.dataset.keepDisabled) {
            delete b.dataset.keepDisabled;
            continue;
          }
          b.disabled = false;
        }
        // A keyboard user who pressed Insert (or a button of the `lock`) and has not moved focus since is on the page
        // by now: the button went dead for the run, or the Stop they tabbed to went with it. Back to the button, now live.
        if (focusIsLost() && (lock.some((b) => b === focusedAtStart) || document.activeElement?.id === "status-stop"))
          focusFirstUsable([focusedAtStart, insertBtn]);
        markActionOutcome();
        // Last: this releases the selection watcher, and it must not be let
        // loose while the lines above are still touching the pane.
        hostWorkFinished();
      }
    };

  return guard;
}
/**
 * Say which host phase we are in. A stalled Office.js sync never throws — it
 * simply never settles — so "Working…" alone cannot tell a slow host from a
 * dead one. Naming the phase makes a stall legible: whatever it says last is
 * where it stopped.
 */
export function phaseNote(phase: InsertPhase, detail?: string) {
  const said: Record<InsertPhase, string> = {
    context: "opening PowerPoint…",
    queue: "building shapes…",
    commit: "sending to PowerPoint…",
    group: "grouping…",
    done: "done",
  };
  // The phase word is itself a catalogue key; the detail (a dynamic id) trails
  // untranslated in parentheses.
  note("Working… {phase}", "busy", { phase: t(said[phase]) + (detail ? ` (${detail})` : "") });
}

/** What `createGuard` hands back: wrap an async click handler so it runs as a guarded host action. */
export type Guard = ReturnType<typeof createGuard>;
