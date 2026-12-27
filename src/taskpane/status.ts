/**
 * The pane's status strip: the note, its colour, the progress bar, the Stop
 * button and the elapsed readout.
 *
 * ── WHY THIS IS ITS OWN MODULE ──────────────────────────────────────────────
 * Both `app.ts` and `harness-ui.ts` write to this strip, and until this file
 * existed the second of them reached it through a module-level `wired` holder:
 * `harness-ui.ts` took `note`, `setProgress` and `noteHostActivity` as injected
 * dependencies, three of the seven it asked for, purely because they lived in
 * `app.ts` and importing them back would have made a cycle. Three of the seven
 * were therefore parameters describing a fact about file layout rather than a
 * fact about the panel.
 *
 * A module both of them import instead of one of them owning it removes that.
 * `i18n.ts`, `focus.ts` and `core/trace.ts` import nothing from the pane, so none of this
 * file's three imports can close a cycle, and the dependency direction is now
 * stated rather than inverted.
 *
 * ── KEEP IT THAT WAY ────────────────────────────────────────────────────────
 * `test/import-cycles.test.ts` deliberately ignores dynamic `import()`, so once
 * `app.ts` loads `harness-ui.ts` dynamically a static `import { note } from
 * "./app"` inside the panel would be a real runtime cycle that the guard cannot
 * see. Nothing here may import `./app`, and neither may `harness-ui.ts`.
 *
 * ── WHAT DID NOT MOVE ───────────────────────────────────────────────────────
 * `guard()` stayed in `action-guard.ts`. It is the pane's action wrapper — it disables
 * buttons, counts host work and runs the insert — and it USES the strip rather
 * than being part of it. Everything below is DOM plus the decisions about what
 * the DOM is allowed to say.
 */
import { keepFocusWhile } from "./focus";
import { t } from "./i18n";
import { onTracePulse } from "../core/trace";

/**
 * The pane's live region. Declared here rather than beside the other DOM
 * handles in `app.ts` because `note` is its only reader — it was 62 lines above
 * the code that used it, in a block about the gallery.
 */
const hostNote = document.getElementById("host-note") as HTMLElement;

/**
 * The strip itself, its progress bar, its elapsed readout and its Stop button.
 * Private: everything that writes to them is below, which is the point.
 */
const statusStrip = document.getElementById("status-strip");
const statusBar = document.getElementById("status-bar");
const statusElapsed = document.getElementById("status-elapsed");
const statusStop = document.getElementById("status-stop") as HTMLButtonElement | null;

/**
 * Show or hide the Stop button for the action in flight.
 *
 * Reset on every show: the button is reused across actions, and one left
 * disabled reading "Stopping…" would greet the next action as already stopping.
 */
export function showStop(on: boolean) {
  stopping = false;
  if (!statusStop) return;
  if (on) {
    statusStop.disabled = false;
    statusStop.textContent = t("Stop");
  }
  // Pressed from the keyboard, Stop is the control that holds focus, and it goes with the run: focus goes to Insert. While
  // Insert is still disabled (the guard re-enables it a line later) nothing is usable yet, and the guard hands it over.
  keepFocusWhile(statusStop, () => statusStop.toggleAttribute("hidden", !on), [document.getElementById("insert")]);
}

/**
 * WHETHER THE NOTE NOW SHOWING IS A BUSY ONE: has the pane reached an end state, or is it still on a phase note.
 *
 * `guard()` prints "Done." when the action it ran left the pane on a busy note. It used to ask that by counting the
 * settled notes posted since the action began, and that broke two ways. An insert always ends on a busy note
 * (`phaseNote("done")` writes "Working… done"), which is why wording could not be compared. And the count was the
 * PANE's, not the action's: while the slow-insert question was open a JSON Import posted "Imported", the Insert saw
 * the count move, believed it had spoken for itself, and finished on "Working… done" in busy blue.
 *
 * Whose note it was cannot be known: `note` has one slot and many writers, handlers and listeners among them that run
 * in the middle of an action. What the slot holds when the action ends can be known. A busy note says nobody has
 * closed this run out; a settled one is on screen for the person to read and must not be overwritten. Language
 * independent, as the count was.
 */
let shownBusy = false;
/** How many notes have been written, so a caller can tell that something was said while it ran. */
let notesWritten = 0;
export const noteStamp = (): number => notesWritten;
/** The note showing when it is a settled error, in the source text `dropNote` compares with; else undefined, as for a standing note with an error added. */
export const standingError = (): string | undefined =>
  shownStatus === "err" && !shownBusy && !added ? shownText : undefined;
let shownStatus: "ok" | "err" | "busy" | "none" = "none";

/** What `loadChartFromSelection` calls its read: the banner makes it in the background and an action makes it to proceed. */
const SELECTION_READ = "reading the selected chart";

/** The note showing was posted by an action on the slide and is where it ended: see `markActionOutcome`. */
let actionOutcome = false;

/** An action has just ended on the note showing: only such a note is added to by a late answer (`noteLateAnswer`). */
export function markActionOutcome(): void {
  // Not a note about what the person typed (`noteUntilEdit`), even when the action posted it.
  actionOutcome = !clearOnEdit;
}

/**
 * A call the pane had given up on has answered. That is a diagnostic, never an outcome: the run log has it already
 * (`withTimeout` traces it), and the note on screen is what the action ended on and must stay. Only an error outcome is
 * added to, in words that do not say the chart landed; a busy, ok or empty note is left alone.
 */
export function noteLateAnswer(msg = ""): void {
  // Only the note an action on the slide ended on: an input note ("Invalid JSON") is about the box, and adding to it would also stop
  // it clearing on edit. A read of the selection changes nothing, so its late answer is no reason to check the slide.
  if (!actionOutcome || shownStatus !== "err" || shownBusy || msg.startsWith(SELECTION_READ)) return;
  const said = t("PowerPoint answered late, after the pane had stopped waiting. Check the slide before trying again.");
  // Several calls can come back late; one sentence covers them.
  if (!hostNote.textContent?.includes(said)) appendToNote(said, "err");
}

let testRunRecording: () => boolean = () => false;

/** The test harness, once loaded, says whether a run is being recorded (it is a dynamic import, so the pane cannot import it). */
export function setTestRunProbe(probe: () => boolean): void {
  testRunRecording = probe;
}

/** The note showing is a busy one, so nothing has said how the run ended. */
export function noteIsBusy(): boolean {
  return shownBusy;
}

/**
 * Whether the note now showing already says the action was stopped.
 *
 * A Stop is said once. Two actions can end on the same stop flag — a second one queued behind a long Update returns
 * early on it — and the second one's guard used to append its own "Stopped — anything already drawn was kept." to the
 * first one's "Stopped — nothing was changed: the chart on the slide is as it was.", two sentences that contradict each other. `note`
 * clears this (any new note is a new statement); `markStopSaid` sets it when the guard posts or appends a Stop note.
 */
export let stopSaid = false;

/** The guard has just put a Stop sentence on the note; a later guard that sees the same stop must not add another. */
export function markStopSaid(): void {
  stopSaid = true;
}

/** The note a successful "Edit selected chart" posts; it holds only while the pane keeps that chart's target. */
export const CHART_LOADED_NOTE = "Chart loaded — edits will update it in place.";
/** The same, with Auto-update off: an edit changes the pane only, until Update chart is pressed. */
export const CHART_LOADED_MANUAL_NOTE = "Chart loaded — press Update chart to change it on the slide.";
/** What an Explode says of the shapes it made, when edits update them in place; the same with Auto-update off. */
export const EXPLODED_IN_PLACE_NOTE = "Exploded to native shapes — edits now update them in place.";
export const EXPLODED_MANUAL_NOTE = "Exploded to native shapes — press Update chart to change them on the slide.";
const autoUpdateOn = (): boolean =>
  (document.getElementById("auto-update") as HTMLInputElement | null)?.checked === true;
/** The "edits update it in place" sentence that is true now: with Auto-update on, the old one; off, the one that names Update chart. */
export function inPlaceNote(of: "loaded" | "exploded"): string {
  if (of === "loaded") return autoUpdateOn() ? CHART_LOADED_NOTE : CHART_LOADED_MANUAL_NOTE;
  return autoUpdateOn() ? EXPLODED_IN_PLACE_NOTE : EXPLODED_MANUAL_NOTE;
}
/** Auto-update was ticked or unticked: a standing note about what edits do now says the other thing. */
export function swapStandingNote(): void {
  for (const of of ["loaded", "exploded"] as const) {
    const now = inPlaceNote(of);
    const other =
      of === "loaded" ? [CHART_LOADED_NOTE, CHART_LOADED_MANUAL_NOTE] : [EXPLODED_IN_PLACE_NOTE, EXPLODED_MANUAL_NOTE];
    if (shownText !== now && other.includes(shownText)) restate(now);
  }
}
/** The four texts that say what an edit does to the chart on the slide: one list for the swap and for the drop. */
const STANDING_NOTES = [CHART_LOADED_NOTE, CHART_LOADED_MANUAL_NOTE, EXPLODED_IN_PLACE_NOTE, EXPLODED_MANUAL_NOTE];
/** The loaded and exploded notes end with the target they described (a gallery pick, a template, an import, Insert as new), whichever was showing. */
export function dropChartLoadedNote(): void {
  if (STANDING_NOTES.includes(shownText)) restate("");
}
/** Put `text` in the place of a standing note, before whatever was added to it. */
function restate(text: string): void {
  const [status, rest] = [shownStatus === "err" ? "err" : "ok", added] as const;
  note(text || rest, status);
  if (text && rest) appendToNote(rest, status);
}
/**
 * What an Update or Explode says when the shape under its target is there and holds no chart settings (a chart whose settings
 * tag write was refused, so it is a picture on the slide that nothing can find). Not "no longer on the slide": it may be there.
 */
export const CHART_SETTINGS_GONE =
  "The add-in can't find that chart by its settings any more. It may still be on the slide — check the slide before inserting it again.";
let shownText = "";
/** What was added to one of the STANDING_NOTES: it stays when the note is swapped or dropped, for it is still true. */
let added = "";
let clearOnEdit = false;
/** Stop was pressed and the run has not ended: a busy note says so, whoever writes it. A settled note ends it (see `note`). */
let stopping = false;
const STOPPING_NOTE = "Stopping — waiting for PowerPoint to finish the step it is on.";

/*
 * WHAT THE NOTE SAYS, AND WHETHER IT SPEAKS ABOUT THE INPUT RATHER THAN THE PANE.
 *
 * A note is a statement with a premise, and the premise can stop holding while
 * the words stay on screen: "Chart loaded - edits will update it in place" after
 * a chart-type pick has dropped the target, or a red "Invalid JSON" after the
 * person has gone on to edit something else. `dropNote` takes away a note whose
 * premise just ended; `noteUntilEdit` posts one that ends at the next edit.
 */

/** Clear the note if it is showing exactly this (English source) text. */
export function dropNote(text: string): void {
  if (shownText === text) note("");
}

/** A note about something the person typed, which is no longer true once they edit anything. */
export function noteUntilEdit(
  text: string,
  status: "ok" | "err" | "none",
  params?: Record<string, string | number>,
): void {
  note(text, status, params);
  clearOnEdit = true;
}

/** An edit was made: clear the note that was only about what came before it. */
export function editMade(): void {
  if (clearOnEdit) note("");
}

/**
 * Write the host note together with its status colour. The colour is a
 * parameter rather than an afterthought because only guard() used to set it,
 * so every other message inherited whatever the previous action left behind —
 * an "Invalid JSON" error rendered in the success green.
 */
export function note(
  text: string,
  status: "ok" | "err" | "busy" | "none" = "none",
  params?: Record<string, string | number>,
) {
  notesWritten++;
  shownText = text;
  added = "";
  shownBusy = status === "busy";
  shownStatus = status;
  clearOnEdit = false;
  actionOutcome = false;
  stopSaid = false;
  if (status !== "busy") stopping = false;
  /**
   * THE STRIP OPENS FIRST, AND THE ORDER IS THE WHOLE POINT.
   *
   * `#host-note` is the pane's live region (`role="status"`, `aria-live`), and
   * `.status-strip[hidden]` is `display: none` in taskpane.css — an author rule,
   * so the collapse is real and not just the UA default. Writing the text before
   * lifting `hidden` therefore mutated a live region inside a `display: none`
   * subtree, and a live region is only announced for a change made while it is
   * rendered: content that appears together WITH the region counts as its
   * initial content, not as an update. The strip ships `hidden` in the markup
   * and `note("")` at boot leaves it that way, so the message this cost was the
   * FIRST of every session — "Working…" on the user's first insert.
   *
   * Un-hiding first makes the write a change to a rendered region, which is what
   * every platform guidance asks for. NOT VERIFIED AGAINST A SCREEN READER —
   * there is none in this harness; what is tested is the DOM ordering, which is
   * the half that is ours. The same ordering is applied to the other live region
   * this pane collapses, `#slow-offer` — see `offerOwnSlide`.
   *
   * Clearing runs the other way round on purpose: hide, then blank. There is
   * nothing to announce about a note being taken away.
   *
   * The text itself goes through the runtime translator so a localized pane
   * announces it in the user's language. `text` is the English source string (an
   * EN catalogue key), optionally carrying {placeholders} that `params` fills
   * after translation.
   */
  keepFocusWhile(statusStrip, () => statusStrip?.toggleAttribute("hidden", !text), [document.getElementById("insert")]);
  // A progress tick after Stop says "Stopping" too: the run is not working on what the tick names any more.
  hostNote.textContent = stopping && status === "busy" ? t(STOPPING_NOTE) : t(text, params);
  hostNote.className = status === "none" ? "hint" : `hint status-${status}`;
  statusBar?.toggleAttribute("hidden", status !== "busy");
  if (status !== "busy") {
    setProgress(null);
  }
}

/**
 * Add a sentence to the note that is showing, in the colour of the outcome it now tells. For an outcome that is two
 * things at once: the note an action posted about what it did, and what the pane adds about how it ended (a Stop that
 * landed after the work was done). `sentence` is already in the pane's language, as `stopNote` returns it.
 */
export function appendToNote(sentence: string, status: "ok" | "err"): void {
  // Nothing settled is showing: the sentence is the note, with the strip open and the progress bar put away.
  if (shownBusy || !shownText) return note(sentence, status);
  notesWritten++;
  hostNote.textContent = `${hostNote.textContent ?? ""} ${sentence}`.trim();
  hostNote.className = `hint status-${status}`;
  shownBusy = false;
  shownStatus = status;
  // No longer the English source text `dropNote` compares with, and no longer only about the input.
  if (STANDING_NOTES.includes(shownText)) added = `${added} ${sentence}`.trim();
  else shownText = hostNote.textContent;
  clearOnEdit = false;
}

/**
 * How far along, when we honestly know: a fraction for work we complete in
 * steps, "busy" for work we hand to PowerPoint in one go.
 *
 * A single insert is ONE context.sync() and Office.js reports nothing until it
 * lands, so any percentage there would be invented — and a bar that sticks at
 * 99% is a worse lie than no bar. Chunked work (the demo deck) really does know,
 * so it gets a real one.
 */
export function setProgress(p: number | "busy" | null) {
  if (!statusBar) return;
  const fill = statusBar.querySelector("i");
  if (p === "busy") {
    statusBar.classList.add("indeterminate");
    if (fill) fill.style.width = "";
  } else {
    statusBar.classList.remove("indeterminate");
    if (fill) fill.style.width = p == null ? "0" : `${Math.round(Math.max(0, Math.min(1, p)) * 100)}%`;
  }
}

/**
 * The last moment anything was heard from a run — see `noteHostActivity`.
 *
 * Module-level rather than passed in, because the two things that need it sit
 * on opposite sides of a module boundary: the trace subscriber in
 * `harness-ui.ts`, which sees every step a run produces, and the elapsed ticker
 * below, which is the only thing on screen while a sync is outstanding.
 */
let lastHostActivity = 0;

/** A run just did something. Bumped per step the renderer takes. */
export function noteHostActivity(now = Date.now()): void {
  lastHostActivity = now;
}

/**
 * How many questions the pane has put to the user and not had answered — see `whileUserDecides`.
 */
let waitingOnUser = 0;

/**
 * Await a question the pane has put to the USER (the slow-insert offer), and
 * stop the host from being blamed for the time it takes to answer.
 *
 * An Insert onto a slide that already holds a chart stops to ask whether to use
 * a slide of its own, and waits for a button. Nothing is running on the host
 * meanwhile, so no trace pulse arrives, and the silence watchdog below counted
 * that wait as PowerPoint's: a reader who came back to the pane a minute later
 * found "PowerPoint has not answered for 60s ... click Refresh there" over a
 * question that was waiting for them, and before that "Working…" over nothing
 * working. Reproduced through the pane against the fake host (no hang there: the
 * pane is waiting for a click, as designed).
 *
 * While the question is open the note says so, the silence reads 0, and when it
 * is answered the silence starts again from that moment and the note goes back
 * to "Working…" for whatever the answer sets going.
 */
export async function whileUserDecides<T>(answer: Promise<T>): Promise<T> {
  waitingOnUser++;
  note("Waiting for your choice below.", "busy");
  try {
    return await answer;
  } finally {
    waitingOnUser--;
    noteHostActivity();
    note("Working…", "busy");
  }
}

/**
 * THE WATCHDOG'S OWN FEED, WIRED HERE BECAUSE THIS IS WHERE IT IS READ.
 *
 * `noteHostActivity` used to be fed only by the testing panel's trace
 * subscriber, which exists only in a pane opened with `?harness=1` and only
 * sees a step while tracing records. Every other pane therefore measured
 * "silent" as "time since the action began", and called a host that was
 * answering throughout dead at the sixty-second mark. `trace()` now pulses
 * whether or not it records, and this is the one place that listens, so the
 * strip no longer depends on which panel happens to be loaded.
 */
onTracePulse(() => noteHostActivity());

/**
 * How long a run may go silent before the pane stops implying it is working.
 *
 * Generous on purpose. A single draw batch on PowerPoint web has been measured
 * at ~17 seconds and a stalled-but-alive sync at 45, so anything under a minute
 * would cry wolf on a host that is merely slow — the failure mode this replaces
 * cuts the other way and is worse, but a warning nobody believes is no warning.
 */
const SILENT_RUN_MS = 60_000;

/**
 * What the elapsed readout should say, given how long the run has been going
 * and how long since anything happened.
 *
 * Pure, and exported, because it is the whole of a decision this project has
 * now watched go wrong on a real host three times: PowerPoint dies, the task
 * pane survives — it is a separate frame, and the `PowerPoint.run` promise it
 * is waiting on simply never settles — and the pane counts upward forever under
 * the word "Working…". The owner is left watching a number climb with no way to
 * tell it from a slow chart. There is no error to catch here and no timeout
 * that helps, because nothing rejects; silence is the only evidence there is.
 */
export function elapsedLabel(elapsedMs: number, silentMs: number): string {
  const secs = `${Math.round(elapsedMs / 1000)}s`;
  return silentMs >= SILENT_RUN_MS ? `${secs} · silent for ${Math.round(silentMs / 1000)}s` : secs;
}

/**
 * Count the seconds while the host works. It is the only number we can report
 * mid-sync, and on a host that takes 20s to draw a chart, a number that moves
 * is the difference between "working" and "dead".
 *
 * Except when it is not, which is why the readout also carries silence. See
 * `elapsedLabel`.
 */
let elapsedTimer: ReturnType<typeof setInterval> | undefined;
let saidSilent = false;
export function startElapsed() {
  const t0 = Date.now();
  stopElapsed();
  noteHostActivity(t0);
  saidSilent = false;
  const tick = () => {
    const now = Date.now();
    const silentMs = waitingOnUser ? 0 : now - lastHostActivity;
    if (statusElapsed) statusElapsed.textContent = elapsedLabel(now - t0, silentMs);
    // Said once, not every second: the note area is shared, and a message that
    // rewrites itself every tick is one nobody reads. It also must not be an
    // "err" — nothing has failed as far as this pane knows, and claiming
    // otherwise over a merely slow host is the mistake in the other direction.
    if (!saidSilent && silentMs >= SILENT_RUN_MS) {
      saidSilent = true;
      // Only a test run records a crashed run, so the sentence about downloading it is said only during one: `guard()` wraps
      // every pane action, and an ordinary Insert has no such button to point at.
      note(
        testRunRecording()
          ? "PowerPoint has not answered for {secs}s. Look at the slide area: if PowerPoint is showing “Sorry, we ran into a problem”, click Refresh there — nothing behind that dialog can answer. If a test run was in progress, its steps are saved and “Download the crashed run” will offer them."
          : "PowerPoint has not answered for {secs}s. Look at the slide area: if PowerPoint is showing “Sorry, we ran into a problem”, click Refresh there — nothing behind that dialog can answer.",
        "busy",
        { secs: Math.round(silentMs / 1000) },
      );
    }
  };
  tick();
  elapsedTimer = setInterval(tick, 1000);
}
export function stopElapsed() {
  clearInterval(elapsedTimer);
  elapsedTimer = undefined;
  saidSilent = false;
  if (statusElapsed) statusElapsed.textContent = "";
}

/**
 * Wire the Stop button, and let it say so the moment it is clicked.
 *
 * A registrar rather than an exported DOM handle, so all four elements of the
 * strip stay private to this file — an exported `statusStop` would put the
 * button's appearance back under two owners, which is the shape this module
 * exists to end. Whether the button is guarded is the caller's decision and
 * stays at the call site.
 *
 * The label changes immediately, before the handler's work can finish. The
 * batch already handed to PowerPoint still has to come back — up to
 * BATCH_TIMEOUT_MS — and without this the pane looks like it ignored the click
 * for as long as that takes.
 */
export function onStopRequested(handler: () => void): void {
  statusStop?.addEventListener("click", () => {
    handler();
    // Said in the note as well as on the button, which a person who is watching the note does not see change. Only over a busy
    // note: a settled one is a result, and it stays.
    if (shownBusy) {
      stopping = true;
      hostNote.textContent = t(STOPPING_NOTE);
    }
    if (statusStop) {
      statusStop.disabled = true;
      statusStop.textContent = t("Stopping…");
    }
  });
}
