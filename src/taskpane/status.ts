/**
 * The pane's status strip: the note, its colour, the progress bar, the Stop
 * button and the elapsed readout.
 *
 * Its own module so that `app.ts` and `harness-ui.ts` can both write to it without importing each other. Nothing here
 * may import `./app`, and neither may `harness-ui.ts`: `test/import-cycles.test.ts` ignores dynamic `import()`, so such
 * a cycle would be invisible to it.
 */
import { keepFocusWhile } from "./focus";
import { t } from "./i18n";
import { onTracePulse } from "../core/trace";

/** The pane's live region. */
const hostNote = document.getElementById("host-note") as HTMLElement;

/** The strip itself, its progress bar, its elapsed readout and its Stop button. Private: everything that writes to them is below. */
const statusStrip = document.getElementById("status-strip");
const statusBar = document.getElementById("status-bar");
const statusElapsed = document.getElementById("status-elapsed");
const statusStop = document.getElementById("status-stop") as HTMLButtonElement | null;

/** Show or hide the Stop button for the action in flight. Reset on every call: the button is reused, and a left-over "Stopping…" must not greet the next action. */
export function showStop(on: boolean) {
  stopping = false;
  runIs("clicked", on);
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
 * Whether the note now showing is a busy (phase) note. `guard()` prints "Done." when its action ends on a busy note:
 * `note` has one slot and many writers, so whose note it was cannot be known, but a busy one means nobody has closed
 * the run out, and a settled one is on screen to be read and must not be overwritten. An insert always ends on a busy
 * note ("Working… done").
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
 * A call the pane had given up on has answered. That is a diagnostic, never an outcome: the note on screen is what the
 * action ended on and must stay. Only an error outcome is added to, in words that do not say the chart landed.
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

/** The words on the note when an action ended there on an error. */
export const shownError = (): string | undefined =>
  shownStatus === "err" && !shownBusy ? (hostNote.textContent ?? undefined) : undefined;

/**
 * Whether the note now showing already says the action was stopped: a Stop is said once, since two actions can end on
 * the same stop flag and their sentences would contradict. `note` clears it; `markStopSaid` sets it.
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
const EXPLODED_IN_PLACE_NOTE = "Exploded to native shapes — edits now update them in place.";
const EXPLODED_MANUAL_NOTE = "Exploded to native shapes — press Update chart to change them on the slide.";
/** What an Explode says of an edit typed while it ran: Auto-update is about to push it, or it waits for the button. */
export const EXPLODED_APPLYING_NOTE =
  "Exploded to native shapes — the edit you made while it ran is being applied by Auto-update.";
export const EXPLODED_WAITING_NOTE =
  "Exploded to native shapes — the edit you made while it ran has not been applied yet. Press Update chart to apply it.";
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
  // The push the note spoke of went with the tick.
  if (shownText === EXPLODED_APPLYING_NOTE && !autoUpdateOn()) restate(EXPLODED_WAITING_NOTE);
}
/** Auto-update has written the pane's edits to the slide: none of them is waiting any more. */
export function editsLanded(): void {
  if (shownText === EXPLODED_APPLYING_NOTE || shownText === EXPLODED_WAITING_NOTE) restate(inPlaceNote("exploded"));
}
/** The texts that say what edits do to the chart on the slide: one list for the swap and for the drop. */
const STANDING_NOTES = [
  CHART_LOADED_NOTE,
  CHART_LOADED_MANUAL_NOTE,
  EXPLODED_IN_PLACE_NOTE,
  EXPLODED_MANUAL_NOTE,
  EXPLODED_APPLYING_NOTE,
  EXPLODED_WAITING_NOTE,
];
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
/** What an action says of a chart it cannot reach by id because the person grouped it with something of their own. */
export const CHART_HELD_IN_GROUP =
  "The chart you are editing sits inside a group you made — ungroup it first, then try again. Nothing was changed.";
let shownText = "";
/** What was added to one of the STANDING_NOTES: it stays when the note is swapped or dropped, for it is still true. */
let added = "";
let clearOnEdit = false;
/** Stop was pressed and the run has not ended: a busy note says so, whoever writes it. A settled note ends it (see `note`). */
let stopping = false;
const STOPPING_NOTE = "Stopping — waiting for PowerPoint to finish the step it is on.";

/** What is in flight: an action somebody pressed, the write of Auto-update, or both, one waiting for the other. */
const running = new Set<"clicked" | "automatic">();
/** The last busy note since a run ended: what the strip goes back to when a note about something else ends. */
let runSaid: Parameters<typeof note> | undefined;

/**
 * A run starts or ends. Its first busy note may be written before it is said to start (`createGuard`), so only an end forgets it: any
 * run's end, for the words may be those of the run that ended, and `note` has some for the one that goes on. With the last one a busy
 * note still showing goes too.
 */
export function runIs(which: "clicked" | "automatic", on: boolean): void {
  if (on) running.add(which);
  else running.delete(which);
  if (on) return;
  runSaid = undefined;
  if (running.size) return;
  if (shownBusy) note("");
  setProgress(null);
}

// A note's premise can stop holding while its words stay on screen. `dropNote` takes away a note whose premise just
// ended; `noteUntilEdit` posts one that ends at the next edit.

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

/** Write the host note together with its status colour, so no message inherits the previous one's. */
export function note(
  text: string,
  status: "ok" | "err" | "busy" | "none" = "none",
  params?: Record<string, string | number>,
) {
  // The strip holds Stop, the bar and the seconds as well: while a run lasts, a note that ends (a cell's, a template's) leaves the run's own.
  // One that somebody pressed always has something to say, or Stop would go with the note.
  if (!text && running.size && runSaid) return note(...runSaid);
  if (!text && running.has("clicked")) return note("Working…", "busy");
  if (status === "busy") runSaid = [text, status, params];
  notesWritten++;
  shownText = text;
  added = "";
  shownBusy = status === "busy";
  shownStatus = status;
  clearOnEdit = false;
  actionOutcome = false;
  stopSaid = false;
  if (status !== "busy" && !running.size) stopping = false;
  // THE STRIP OPENS FIRST, AND THE ORDER MATTERS: `#host-note` is a live region, and one written while inside a
  // `display: none` strip is not announced (its text counts as initial content). Clearing runs the other way:
  // hide, then blank. Not verified against a screen reader; the DOM order is what is tested.
  // `text` is the English source string (a catalogue key), translated here; `params` fills its {placeholders} after.
  keepFocusWhile(statusStrip, () => statusStrip?.toggleAttribute("hidden", !text), [document.getElementById("insert")]);
  // A progress tick after Stop says "Stopping" too: the run is not working on what the tick names any more.
  hostNote.textContent = stopping && status === "busy" ? t(STOPPING_NOTE) : t(text, params);
  hostNote.className = status === "none" ? "hint" : `hint status-${status}`;
  statusBar?.toggleAttribute("hidden", status !== "busy");
  if (status !== "busy" && !running.size) setProgress(null);
}

/**
 * Add a sentence to the note that is showing, in the colour of the outcome it now tells (for example a Stop that landed
 * after the work was done). `sentence` is already in the pane's language, as `stopNote` returns it.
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
 * How far along, when we honestly know: a fraction for chunked work (the demo deck), "busy" for work handed to
 * PowerPoint in one go. A single insert is ONE context.sync() that reports nothing until it lands, so a percentage
 * there would be invented.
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

/** The last moment anything was heard from a run (see `noteHostActivity`). */
let lastHostActivity = 0;

/** A run just did something. */
export function noteHostActivity(now = Date.now()): void {
  lastHostActivity = now;
}

/** How many questions the pane has put to the user and not had answered (see `whileUserDecides`). */
let waitingOnUser = 0;
export const askingUser = (): boolean => waitingOnUser > 0;

/**
 * Await a question the pane has put to the USER (the slow-insert offer) without blaming the host for the wait: nothing
 * runs on the host meanwhile, so the silence watchdog must not count it. While it is open the note says so and the
 * silence reads 0; once answered the silence restarts and the note goes back to "Working…".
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

// The watchdog's feed: `trace()` pulses whether or not it records, so every pane (not only `?harness=1`) measures silence.
onTracePulse(() => noteHostActivity());

/** How long a run may go silent before the pane stops implying it is working. Generous: a draw batch on PowerPoint web has
 * taken ~17 s and a stalled-but-alive sync 45 s. A call may be waited for longer (`READBACK_TIMEOUT_MS`), and that wait is worth saying. */
const SILENT_RUN_MS = 60_000;

/**
 * What the elapsed readout should say, given how long the run has been going and how long since anything happened.
 * When PowerPoint dies the task pane survives and its `PowerPoint.run` promise never settles, so nothing rejects:
 * silence is the only evidence there is.
 */
export function elapsedLabel(elapsedMs: number, silentMs: number): string {
  const secs = `${Math.round(elapsedMs / 1000)}s`;
  return silentMs >= SILENT_RUN_MS ? `${secs} · silent for ${Math.round(silentMs / 1000)}s` : secs;
}

/** Count the seconds while the host works: the only number we can report mid-sync. The readout also carries silence (`elapsedLabel`). */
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
    // Said once, not every second, and busy rather than "err": nothing is known to have failed.
    if (!saidSilent && silentMs >= SILENT_RUN_MS) {
      saidSilent = true;
      // Only a test run records a crashed run, so the sentence about downloading it is said only during one.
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
 * Wire the Stop button, and let it say so the moment it is clicked: the call already handed to PowerPoint still has
 * to come back (up to BATCH_TIMEOUT_MS or READBACK_TIMEOUT_MS), and the pane would look as if it ignored the click.
 */
export function onStopRequested(handler: () => void): void {
  statusStop?.addEventListener("click", () => {
    handler();
    // Said in the note too, over a busy one and one about something typed meanwhile: a settled one is a result, and it stays.
    stopping = true;
    if (shownBusy) hostNote.textContent = t(STOPPING_NOTE);
    else if (clearOnEdit) note("");
    if (statusStop) {
      statusStop.disabled = true;
      statusStop.textContent = t("Stopping…");
    }
  });
}
