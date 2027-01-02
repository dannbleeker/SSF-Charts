import { DEFAULT_SIZE } from "../core/chart";
import { CHART_KINDS, sampleConfig } from "../core/samples";
import { setTracing, trace } from "../core/trace";
import type { ChartConfig, ChartKind } from "../core/types";
// The Testing panel is NOT imported here: it is loaded on demand (`import("./harness-ui")` in `wireInsert`), which
// keeps its code out of every user's bundle.
import { lazy } from "../render/lazy";
import {
  isPowerPointHost,
  onLateSync,
  readDeckStyle,
  requestStop,
  warmCustomXmlSurface,
  type EditTarget,
} from "../render/powerpoint";
import { createGuard, sayFailure } from "./action-guard";
import { renderGallery, applyConfig, noteClipped, wireTypeSearch } from "./apply-config";
import { setAutoUpdatePush, wireAutoUpdateToggle } from "./auto-update";
import { batchClauses, insertChartBatch } from "./batch-insert";
import { leftOnSlideBy, markOfLeftChart, strayScratchSentence } from "./failed-draw";
import { takeStrayScratchSlides } from "../render/scratch-leftover";
import { wireBuildStamp } from "./build-stamp";
import { wirePicturePreference } from "./chart-picture";
import { $, optionsHost } from "./dom";
import { drawnSize, followPressed, paneStillHolds } from "./edit-target";
import { wireAgendaInsert, wireElementInserts } from "./element-inserts";
import { wireElementPreviews } from "./elements-ui";
import { wireAgendaPreview } from "./agenda-ui";
import { doExplode, paneAtPress } from "./explode";
import { CONFIG_HASH, refusedShape, wireExportIo } from "./export-io";
import { errorLine, localizePane, tn } from "./i18n";
import { updateGroupCounts, renderOptions } from "./options-panel";
import { wireActionsMenu, wireSizeInputs, wireTabs, wireTitleInput } from "./pane-chrome";
import { currentConfig, sameChart, state, styleInForce, styleSources } from "./pane-state";
import { drawPreview, renderActionState, renderPreview } from "./preview";
import { noteAboutBoxUntilEdit, readJsonBox } from "./json-box";
import { selectionAtPress } from "./pressed-selection";
import { doLoadSelection, lastLoad, paneFingerprint } from "./selection-load";
import { hostWorkFinished, hostWorkStarted, watchSelection } from "./selection-watch";
import { wireDatasheet } from "./sheet-history";
import { insertNewChart } from "./insert-new-chart";
import { doSameScale, sameScaleNote } from "./same-scale";
import {
  appendToNote,
  dropNote,
  editsLanded,
  markActionOutcome,
  note,
  noteLateAnswer,
  noteStamp,
  runIs,
  onStopRequested,
  standingError,
} from "./status";
import { syncHostOnlyButtons } from "./host-buttons";
import { saveStyleToDeck, stylesAtPress, takeStyleFromDeck, wireStyleButtons } from "./style-ui";
import { guardHeldKeys } from "./held-key";
import { wireTemplates } from "./template-ui";
import { takeUpdateLandedClean, updateChartOnSlide, updateLeftShapes } from "./update-chart";
import { inWriteTurn, writeInFlight } from "./write-turn";

// Re-exported for the tests that reach them through the pane's entry module.
export { layOutValueLines } from "./value-lines";
export { sameScaleNote };

/**
 * Wire every control that works without PowerPoint, and draw the first chart. The host-only buttons are
 * `wireInsert`'s, once Office is ready.
 */
function wirePaneControls(): void {
  guardHeldKeys();
  wireDatasheet();
  wireTitleInput();
  wireTabs();
  wireActionsMenu();
  wireTypeSearch();
  optionsHost.addEventListener("change", updateGroupCounts);
  /**
   * The remembered picture preference, shown: `state.renderImage` is seeded from storage at boot, but the checkbox
   * is only synced from state in `applyConfig`, which runs on LOAD. Without this the pane would insert pictures while
   * its box says shapes.
   */
  {
    const renderBox = document.getElementById("render-image") as HTMLInputElement | null;
    if (renderBox) renderBox.checked = state.renderImage;
  }
  renderGallery();
  renderOptions();
  renderPreview();
  renderActionState();
  wireExportIo();
  wireElementPreviews();
  wireTemplates();
  wireStyleButtons();
  wireAgendaPreview();
  wireAutoUpdateToggle();
  wirePicturePreference();
}

/**
 * The refusal or failure an automatic push left on the note (the red "Nothing to update", "Auto-update failed", ...). The next
 * push that redraws the SAME chart with nothing to tell takes it away if it is still the note showing: the chart IS on the slide
 * now and the red line would say it is not. Kept only from a push that left nothing standing on the slide
 * (shapes or a slide the note still has to tell of), and compared by its text, so a note about
 * something else (an Explode, a bad JSON box) is never taken.
 */
let leftByAutoPush: { said: string; chart: EditTarget | null } | undefined;

// The timer's write is the pane's own Update; it is handed over here because the
// preview that arms it sits below the insert flow in the import graph.
// A failure here has no clicked control to attribute it to, so it names itself;
// apart from that it says what a clicked action says of one.
setAutoUpdatePush(() => {
  const pressed = chartAtPress();
  hostWorkStarted();
  // The timer has no `guard()`, so it takes the turn a clicked action gets there. All it says is said inside the turn: a
  // failure posted after it would be written over by the action next in line.
  return inWriteTurn(async () => {
    takeUpdateLandedClean();
    const stamp = noteStamp();
    const startedAt = Date.now();
    const chart = pressed.held.target;
    let failure: unknown;
    runIs("automatic", true);
    try {
      await runInsert(false, pressed);
    } catch (err) {
      failure = err;
      sayFailure(err, "auto-update", Date.now() - startedAt);
    } finally {
      runIs("automatic", false);
      // Not under a guard, so the blank slide an off-screen redraw could not remove is said here (see `takeStrayScratchSlides`).
      const stray = takeStrayScratchSlides();
      if (stray) appendToNote(strayScratchSentence(stray), "err");
      // Where this write ended, however it did (a red note it posted on return too): a call PowerPoint answers late
      // is added to it, as after any guarded action (`createGuard`).
      markActionOutcome();
      const left = updateLeftShapes();
      if (takeUpdateLandedClean()) {
        if (leftByAutoPush && sameChart(leftByAutoPush.chart, chart)) {
          dropNote(leftByAutoPush.said);
          leftByAutoPush = undefined;
        }
        editsLanded();
      } else if (noteStamp() !== stamp) {
        // A note that tells of shapes or a slide still standing is not taken away by a later clean push: they are still there.
        const stays = left || stray !== undefined || (failure !== undefined && leftOnSlideBy(failure));
        const said = stays ? undefined : standingError();
        leftByAutoPush = said === undefined ? undefined : { said, chart: pressed.held.target ?? chart };
      }
    }
  }).finally(hostWorkFinished);
});
wirePaneControls();

/** What a press of Insert or Update is about: the chart in the pane then, and the chart on the slide it stands for. */
interface PressedChart {
  /** Whether the pane held a chart from the slide, so the press is an update. */
  updating: boolean;
  held: { target: EditTarget | null; config: ChartConfig };
  /** Another write was in flight, so the press waits. */
  waited: boolean;
  /** How often Edit selected chart had loaded a chart (`lastLoad`). */
  loads: number;
}

const chartAtPress = (): PressedChart => ({
  updating: state.editTarget !== null,
  waited: writeInFlight(),
  loads: lastLoad.seq,
  held: followPressed({ target: state.editTarget, config: currentConfig() }),
});

async function runInsert(asNew: boolean, pressed: PressedChart) {
  // The chart this action works on, read BEFORE its first await and carried through every one after it:
  // `state.editTarget` is whatever the pane holds NOW, and the pane keeps moving while the host works (see
  // `paneStillHolds`).
  const began = pressed.held.target;
  // One that waited while the pane kept its chart takes what the pane holds now: the edits typed since, and the size the write
  // before it kept. If the pane has gone to another chart, it takes the chart as it was at the press. The size a chart is
  // drawn at is worked out per slide (`planInsert`) and never carried between them.
  // One read back from the slide meanwhile (Edit selected chart on the same chart) is the slide as it was before this press: the
  // press stands, and the pane goes back to it unless something was typed on top.
  const reloaded = pressed.waited && lastLoad.seq !== pressed.loads;
  const holds = pressed.waited && began !== null && paneStillHolds(began);
  if (reloaded && holds && paneFingerprint() === lastLoad.fingerprint) applyConfig(pressed.held.config, began);
  const stillThere = holds && !reloaded;
  const base = stillThere ? currentConfig() : pressed.held.config;
  /**
   * An update that waited for its turn and found no chart to update is over, not a new insert. A clicked Update waits
   * behind an auto-update's write, which can end by clearing the
   * target with the chart still on the slide, and falling through to the new-chart branch would put a second copy
   * next to it. The write ahead ended with a note of its own that says why, and the guard
   * says that one again after this one.
   */
  if (!asNew && pressed.updating && !began) {
    trace("pane", "queued update dropped: the write before it left no chart to update");
    note("Nothing was updated.", "err");
    return;
  }
  if (!asNew && began) {
    try {
      await updateChartOnSlide(base, began, drawnSize(base));
    } catch (err) {
      if (!paneStillHolds(pressed.held.target ?? began)) markOfLeftChart(err);
      throw err;
    }
    return;
  }
  await insertNewChart(base, began);
}

/** What Insert batch reads as it is pressed: a style imported while it waits for its turn belongs to the next one. */
const batchAtPress = () => ({ box: readJsonBox(), style: styleInForce() });

/**
 * The charts in the JSON box for Insert batch, as it stood when the button was pressed: an array, or one config. Text that is not JSON gets Import's
 * "Invalid JSON: ..." note and no charts; the parser's bare message reads as an add-in crash.
 */
function batchConfigs(box: string): ChartConfig[] | undefined {
  let parsed: unknown;
  try {
    parsed = JSON.parse(box);
  } catch (err) {
    noteAboutBoxUntilEdit("Invalid JSON: {error}", "err", { error: err instanceof Error ? err.message : String(err) });
    return undefined;
  }
  return (Array.isArray(parsed) ? parsed : [parsed]) as ChartConfig[];
}

/**
 * Wire the pane's controls. Everything the product needs is wired synchronously; the single `await`, the last
 * statement in the Office branch, loads the Testing panel's chunk. `harnessReady` settles when that is done, and
 * nothing in the product waits on it.
 */
async function wireInsert() {
  const insertBtn = $("insert") as HTMLButtonElement;
  const insertNewBtn = $("insert-new") as HTMLButtonElement;
  const loadBtn = $("load-selection") as HTMLButtonElement;
  if (isPowerPointHost()) {
    note("");
    sayAboutLink();
    insertBtn.disabled = false;
    loadBtn.disabled = false;
    const guard = createGuard(insertBtn);
    // Not through `guard()`: this button must stay live WHILE a guarded action runs, the one state `guard()` disables
    // things in. It queues no host work: it sets a flag the render loops read at their next batch boundary (and ends the
    // wait on a silent host after a short grace). Its
    // "Stopping…" feedback lives with the strip (`onStopRequested`).
    onStopRequested(requestStop);
    insertBtn.addEventListener(
      "click",
      guard((pressed) => runInsert(false, pressed), chartAtPress),
    );
    insertNewBtn.addEventListener(
      "click",
      guard((pressed) => runInsert(true, pressed), chartAtPress),
    );
    loadBtn.addEventListener("click", guard(doLoadSelection, undefined, true));
    $("selection-banner-load").addEventListener("click", guard(doLoadSelection, undefined, true));
    // Explode needs the same host surface as "Edit selected chart" (it reads the
    // selection's tag), so it lives or dies with the same gate.
    const explodeBtn = $("explode") as HTMLButtonElement;
    explodeBtn.disabled = false;
    explodeBtn.addEventListener("click", guard(doExplode, paneAtPress));
    // They talk to PowerPoint, which can take its time: guarded, so the pane says that it works and no late answer covers another action's note.
    $("style-to-deck").addEventListener("click", guard(saveStyleToDeck, stylesAtPress));
    $("style-from-deck").addEventListener("click", guard(takeStyleFromDeck, stylesAtPress));
    watchSelection();
    const sameScaleBtn = $("same-scale") as HTMLButtonElement;
    sameScaleBtn.disabled = false;
    sameScaleBtn.addEventListener(
      "click",
      guard(() => doSameScale("deck")),
    );
    const sameScaleSelBtn = $("same-scale-sel") as HTMLButtonElement;
    sameScaleSelBtn.disabled = false;
    sameScaleSelBtn.addEventListener(
      "click",
      guard((selection) => doSameScale("selection", selection), selectionAtPress),
    );
    const batchBtn = $("json-insert-batch") as HTMLButtonElement;
    batchBtn.disabled = false;
    batchBtn.addEventListener(
      "click",
      guard(async ({ box, style }) => {
        const configs = batchConfigs(box);
        if (!configs) return;
        const ran = await insertChartBatch(configs, style);
        // Stopped between charts: `guard` posts the stop, and a count here would read as a verdict on a cut-short batch.
        if (ran.stopped) return;
        /**
         * One composed note, not sequential `note()` calls into a channel that holds one value: with both a rescue and
         * a degrade only the last would survive, and the rescued charts are exactly the ones "Explode to native
         * shapes" turns back. `sameScaleNote` is the shared composer: outcome first, one clause per non-zero
         * qualifier, `err` only when something degraded or was skipped.
         */
        const said = sameScaleNote({
          ...batchClauses(ran, configs.length),
          rescued: ran.rescued
            ? tn(
                ran.rescued,
                '1 chart was too dense for this host and went in as a picture — "Explode to native shapes" turns it back in the desktop app.',
                '{n} charts were too dense for this host and went in as pictures — "Explode to native shapes" turns them back in the desktop app.',
                { n: ran.rescued },
              )
            : "",
          degraded: ran.degraded
            ? tn(
                ran.degraded,
                "1 image chart fell back to native shapes.",
                "{n} image charts fell back to native shapes.",
                {
                  n: ran.degraded,
                },
              )
            : "",
        });
        note(said.text, said.status);
      }, batchAtPress),
    );
    wireElementInserts(guard);
    wireAgendaInsert(guard);
    // A call we gave up on may still answer. The run log has it (`withTimeout` traces it); the note keeps the
    // action's own outcome and only an error outcome is added to (`noteLateAnswer`).
    onLateSync(noteLateAnswer);
    /**
     * The Testing panel, loaded ONLY when the pane was opened with `?harness=1`, as a dynamic import so its modules
     * (`harness-ui.ts` and what only it imports) stay out of a user's download. A build flag would be wrong: the
     * bundle users get must be the artifact the round loop tests, and a dynamic import is the same artifact at the
     * same sha, split in two.
     *
     * Through `lazy()`: a deploy replaces the hashed `assets/` directory, so a pane open across one holds an index
     * naming chunks the server no longer has, and a bare `import()` would show a raw browser message about a URL.
     *
     * Caught, not thrown: a pane whose panel would not load is still a working pane, so the note says what happened
     * and `wireInsert` resolves anyway.
     *
     * `guard` is passed, for it is this closure's, and that module cannot import this one without closing an ESM cycle.
     */
    if (harnessWanted) {
      try {
        const panel = await lazy(() => import("./harness-ui"), "the testing panel");
        panel.wireHarness(guard);
        // Only now: the section stays out of the accessibility tree until its buttons have listeners (see
        // `revealTestingSection`).
        revealTestingSection();
      } catch (err: unknown) {
        // Left hidden on purpose: a panel of dead buttons is worse than no
        // panel, and this is the note that says which happened.
        note(errorLine(err), "err");
      }
    }
  } else {
    insertBtn.disabled = true;
    loadBtn.disabled = true;
    ($("agenda-insert") as HTMLButtonElement).disabled = true;
    note("Not running inside PowerPoint — use Download SVG, or sideload the manifest to insert native shapes.");
    sayAboutLink();
    // No host, so no panel to wire; showing the section is what this branch has always rendered.
    revealTestingSection();
  }
}

// Ribbon deep-link: taskpane.html?kind=waterfall preselects a chart type;
// ?tab=elements opens a tab and ?el=harvey scrolls to that element's card, flashes it and puts the keyboard on its first control
// (the ribbon's "Insert element" menu uses these).
const deepLink = new URLSearchParams(location.search);

/**
 * Does the Testing section have to be asked for, or is it simply there? The section is the round-loop harness (demo
 * deck, self-test, host probe, run log, clean up), written for the person who runs the loop, not for a user or a
 * store reviewer.
 *
 * A URL parameter (`?harness=1`) and not a build flag: the bundle users get must be the bundle the round loop tests,
 * and `round.mjs` refuses to run when HEAD and the deployed stamp differ. Only the manifest differs:
 * `manifest-harness.xml`, which `round.mjs` sideloads, carries `?harness=1` on every task-pane URL, and the users'
 * manifest does not.
 *
 * Hidden, not removed: `hidden` takes the section out of the accessibility tree, which `round.mjs` searches, while
 * the nodes stay in place for the queries made at init. It stops a user SEEING the section; the dynamic import (see
 * `wireInsert`) stops them downloading it.
 */
const TESTING_UI_NEEDS_OPT_IN = true;
/** Whether this pane is allowed the Testing panel at all. */
const harnessWanted = !TESTING_UI_NEEDS_OPT_IN || deepLink.get("harness") === "1";
if (TESTING_UI_NEEDS_OPT_IN && deepLink.get("harness") !== "1") {
  const testing = document.getElementById("testing-section");
  if (testing) testing.hidden = true;
  // Hiding a control does not turn it off: `#demo-trace` lives inside the section, ships `checked`, and `wireInsert`
  // reads it at boot to call `setTracing(true)`. Both halves, because the order is not guaranteed: unchecking covers
  // `wireInsert` not having run yet, `setTracing(false)` covers it having run.
  const traceToggle = document.getElementById("demo-trace") as HTMLInputElement | null;
  if (traceToggle) traceToggle.checked = false;
  setTracing(false);
}

/**
 * The panel does not appear until its buttons work. `#testing-section` ships visible, and the dynamic import opens a
 * window in which every `demo-*` button is present and inert; `round.mjs` finds its buttons by name in the
 * accessibility tree and would click one into nothing. Hidden until the panel is wired, "findable" and "works" are
 * the same fact.
 *
 * Not in the gate block above: that block is the opt-OUT, matched by `test/manifest.test.ts` as a unit, and this is
 * the opposite case.
 */
if (harnessWanted) {
  const testing = document.getElementById("testing-section");
  if (testing) testing.hidden = true;
}

/** The panel is wired (or, on a non-host pane, never will be). Show it. */
function revealTestingSection(): void {
  if (!harnessWanted) return;
  const testing = document.getElementById("testing-section");
  if (testing) testing.hidden = false;
}

/** The base64 of a shared link without what a chat or mail client stuck to its end: a line break, a full stop, a bracket, a quote. */
function linkPayload(hash: string): string {
  const raw = hash
    .slice(CONFIG_HASH.length)
    .replace(/%[0-9a-f]{2}/gi, (code) => String.fromCharCode(parseInt(code.slice(1), 16)));
  // Walked from the end: a pattern anchored there tries every start, which a long crafted link makes quadratic.
  let end = raw.length;
  while (end > 0 && !/[A-Za-z0-9+/=]/.test(raw[end - 1])) end--;
  return raw.slice(0, end);
}

/**
 * What there is to say about the shared link the pane was opened with. Said once boot has drawn its first preview, which clears a note
 * that is only about an input, and again when Office answers, whose own note (`wireInsert`) takes its place, whichever comes last.
 */
let sayAboutLink = (): void => {};
function saysOfLink(say: () => void): void {
  sayAboutLink = say;
  setTimeout(say, 0);
}

const requestedKind = deepLink.get("kind");
if (requestedKind && CHART_KINDS.some((k) => k.kind === requestedKind)) {
  applyConfig(sampleConfig(requestedKind as ChartKind), null, true, "baseline");
}
/**
 * Open the chart of a shared link (#c=<base64 config>), if the address holds one. A link damaged on the way (cut short, a full stop or
 * a line break stuck to its end) is read after its trailing non-base64 characters are dropped; one that still cannot be read says so
 * and leaves the pane its chart, and an empty "#c=" is no link.
 */
function openLink(history: "baseline" | "swap", say: (note: () => void) => void): void {
  if (!location.hash.startsWith(CONFIG_HASH) || location.hash.length <= CONFIG_HASH.length) return;
  try {
    const cfg = JSON.parse(decodeURIComponent(atob(linkPayload(location.hash)))) as ChartConfig;
    // The same shape check as the JSON box and the templates, a config with no kind included: a link that is no chart
    // says so and touches nothing.
    if (refusedShape(cfg, cfg, true)) say(() => refusedShape(cfg, cfg, true));
    else {
      const linked = { ...DEFAULT_SIZE, ...cfg };
      applyConfig(linked, null, false, history);
      say(() => noteClipped(linked) || note("Chart loaded from a shared link.", "ok"));
    }
  } catch {
    // The person who followed the link is told that the chart is not the one they were sent.
    say(() => note("That link could not be read. It may have been cut short when it was copied.", "err"));
  }
}
// After ?kind, so an explicit link wins.
openLink("baseline", saysOfLink);
// A browser loads nothing when only the part after # changes: a link pasted into a tab that already shows the pane. Ctrl+Z goes back.
window.addEventListener("hashchange", () => openLink("swap", (say) => say()));
const requestedTab = deepLink.get("tab");
if (requestedTab) {
  // Match on the dataset value rather than interpolating the parameter into a selector: `?tab=chart"]` would make
  // `querySelector` throw at module top level and abort the rest of boot. An unknown tab is ignored silently.
  [...document.querySelectorAll<HTMLButtonElement>(".tabs .tab")]
    .find((el) => el.dataset.tab === requestedTab)
    ?.click();
}
const requestedEl = deepLink.get("el");
if (requestedEl) {
  const card = document.getElementById(`${requestedEl}-insert`)?.closest(".el-card");
  if (card) {
    card.scrollIntoView({ block: "center" });
    // After the scroll, and without a second one: the keyboard starts in the card the ribbon button named.
    card
      .querySelector<HTMLElement>(
        "input:not(:disabled), select:not(:disabled), textarea:not(:disabled), button:not(:disabled)",
      )
      ?.focus({ preventScroll: true });
    card.classList.add("el-flash");
    setTimeout(() => card.classList.remove("el-flash"), 1600);
  }
}

wireBuildStamp();
wireSizeInputs();

/**
 * Resolves once the Testing panel has been wired, or once it is settled that it will not be. The panel's chunk comes
 * in through `import()`, so there is a window after `app.ts` evaluates in which `#demo-insert` exists and has no
 * listener; tests, and anything else in the page that needs to know, wait on this one signal.
 *
 * It resolves on failure too, deliberately: "the wiring has been attempted" is the contract, and a stale-build
 * failure is already reported in the note. It starts resolved so a pane whose `Office.onReady` never fires is not
 * waited on forever.
 */
export let harnessReady: Promise<void> = Promise.resolve();

if (typeof Office !== "undefined" && Office.onReady) {
  Office.onReady(() => {
    harnessReady = wireInsert();
    // Ask again now that there is an answer: the module-scope call ran before `Office.context` existed (see
    // `syncHostOnlyButtons`).
    syncHostOnlyButtons();
    // The deck's own style, if it carries one. Fired and forgotten: the pane is usable before it answers, and a host
    // that cannot store one (or a deck with none) leaves the browser's style in force. It re-renders only when there
    // is something to show.
    // Warm first, then read: the first custom-XML call after a pane loads fails on this host and the second works. A
    // retry inside the read spent the good second call and left the diagnostic probe third, which then did not answer.
    void warmCustomXmlSurface()
      .then(() => readDeckStyle())
      .then((style) => {
        if (!style) return;
        styleSources.deck = style;
        // Drawn, not rendered: `renderPreview` arms Auto-update, and this read can land long after a chart was opened,
        // which would rewrite a chart nobody edited with the deck's style. The pane is learning here, not editing (as
        // `applyConfig` draws with `drawPreview`).
        drawPreview();
      });
    try {
      localizePane(Office.context.displayLanguage);
    } catch {
      /* no display language available */
    }
  });
} else {
  harnessReady = wireInsert();
  localizePane(new URLSearchParams(location.search).get("lang") ?? undefined);
}
