import { DEFAULT_SIZE } from "../core/chart";
import { CHART_KINDS, sampleConfig } from "../core/samples";
import { setTracing, trace } from "../core/trace";
import type { ChartConfig, ChartKind } from "../core/types";
// The Testing panel is NOT imported here — it is loaded on demand, and that is
// what keeps ~13,400 lines of harness out of every user's bundle. See the
// `import("./harness-ui")` in `wireInsert`.
import { lazy } from "../render/lazy";
import {
  errorText,
  isPowerPointHost,
  isStopped,
  onLateSync,
  readDeckStyle,
  requestStop,
  warmCustomXmlSurface,
} from "../render/powerpoint";
import { createGuard, keepDisabled } from "./action-guard";
import { renderGallery, applyConfig, wireTypeSearch } from "./apply-config";
import { setAutoUpdatePush, wireAutoUpdateToggle } from "./auto-update";
import { batchClauses, insertChartBatch } from "./batch-insert";
import { leftOnSlideBy, strayScratchSentence } from "./failed-draw";
import { takeStrayScratchSlides } from "../render/scratch-leftover";
import { wireBuildStamp } from "./build-stamp";
import { boundedRaster, isWebHost, wirePicturePreference } from "./chart-picture";
import { $, optionsHost } from "./dom";
import { wireAgendaInsert, wireElementInserts } from "./element-inserts";
import { wireElementPreviews } from "./elements-ui";
import { wireAgendaPreview } from "./agenda-ui";
import { doExplode } from "./explode";
import { CONFIG_HASH, refusedShape, wireExportIo } from "./export-io";
import { errorLine, localizePane, tn } from "./i18n";
import { updateGroupCounts, renderOptions } from "./options-panel";
import { wireActionsMenu, wireSizeInputs, wireTabs, wireTitleInput } from "./pane-chrome";
import { currentConfig, state, styleSources } from "./pane-state";
import { drawPreview, renderActionState, renderPreview } from "./preview";
import { noteAboutBoxUntilEdit, readJsonBox } from "./json-box";
import { doLoadSelection } from "./selection-load";
import { hostWorkFinished, hostWorkStarted, watchSelection } from "./selection-watch";
import { wireDatasheet } from "./sheet-history";
import { insertNewChart } from "./insert-new-chart";
import { doSameScale, sameScaleNote } from "./same-scale";
import {
  appendToNote,
  dropNote,
  markActionOutcome,
  note,
  noteLateAnswer,
  noteStamp,
  onStopRequested,
  standingError,
} from "./status";
import { syncHostOnlyButtons } from "./host-buttons";
import { wireStyleButtons } from "./style-ui";
import { guardHeldKeys } from "./held-key";
import { wireTemplates } from "./template-ui";
import { takeUpdateLandedClean, updateChartOnSlide, updateLeftShapes } from "./update-chart";
import { inWriteTurn } from "./write-turn";

// Re-exported for the tests that reach them through the pane's entry module.
export { layOutValueLines } from "./value-lines";
export { sameScaleNote };

/**
 * Wire every control that works without PowerPoint, in the order the pane has
 * always booted them, and draw the first chart. The host-only buttons are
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
   * THE REMEMBERED PICTURE PREFERENCE, SHOWN.
   *
   * `state.renderImage` is seeded from storage when the pane boots, but the only
   * place the checkbox is synced from state is `applyConfig` — which runs when a
   * chart is LOADED, not at startup. Without this line the pane would open with
   * the preference on and the box unticked: it would insert pictures while
   * telling the user it was drawing shapes, which is a worse fault than not
   * remembering the choice at all.
   *
   * Found by the test for the preference, not by reading the code.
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
 * push that redraws the chart with nothing to tell takes it away if it is still the note showing: the chart IS on the slide
 * now and the red line would say it is not. Kept only from a push that left nothing standing on the slide
 * (shapes or a slide the note still has to tell of), and compared by its text, so a note about
 * something else (an Explode, a bad JSON box) is never taken.
 */
let leftByAutoPush: string | undefined;

// The timer's write is the pane's own Update; it is handed over here because the
// preview that arms it sits below the insert flow in the import graph.
// A failure here has no clicked control to attribute it to, so it names itself;
// a stop is the user's own doing and stays silent.
setAutoUpdatePush(() => {
  takeUpdateLandedClean();
  const stamp = noteStamp();
  let failure: unknown;
  return doInsert(false)
    .catch((err: unknown) => {
      failure = err;
      if (isStopped(err)) return;
      trace("pane", "auto-update failed", { error: errorText(err) });
      note("Auto-update failed: {error}", "err", { error: errorLine(err) });
    })
    .finally(() => {
      // Not under a guard, so the blank slide an off-screen redraw could not remove is said here (see `takeStrayScratchSlides`).
      const stray = takeStrayScratchSlides();
      if (stray) appendToNote(strayScratchSentence(stray), "err");
      // Where this write ended, however it did (a red note it posted on return too): a call PowerPoint answers late
      // is added to it, as after any guarded action (`createGuard`).
      markActionOutcome();
      const left = updateLeftShapes();
      if (takeUpdateLandedClean()) {
        if (leftByAutoPush !== undefined) dropNote(leftByAutoPush);
        leftByAutoPush = undefined;
      } else if (noteStamp() !== stamp) {
        // A note that tells of shapes or a slide still standing is not taken away by a later clean push: they are still there.
        const stays = left || stray !== undefined || (failure !== undefined && leftOnSlideBy(failure));
        leftByAutoPush = stays ? undefined : standingError();
      }
    });
});
wirePaneControls();

async function doInsert(asNew: boolean) {
  hostWorkStarted();
  // Whether this was an UPDATE when it was asked for — read now, before it waits
  // for a turn. See `runInsert`.
  const updating = !asNew && state.editTarget !== null;
  try {
    return await inWriteTurn(() => runInsert(asNew, updating));
  } finally {
    hostWorkFinished();
  }
}

async function runInsert(asNew: boolean, updating = false) {
  // The pane's own config; the size a chart is drawn at is worked out per slide (`planInsert`) and never carried between them.
  const base = currentConfig();
  // The chart this action works on, read BEFORE its first await and carried
  // through every one after it. `state.editTarget` is whatever the pane holds
  // NOW, and the pane keeps moving while the host works — see `paneStillHolds`.
  // Reading it after `await chartPicture` sent the config of the chart the
  // action began with to whichever chart the user had loaded in the meantime.
  const began = state.editTarget;
  // The size the pane held then, for the same reason: see `adoptKeptSize` below.
  const sizeAtStart = { width: state.width, height: state.height };
  /**
   * AN UPDATE THAT WAITED FOR ITS TURN AND FOUND NO CHART TO UPDATE IS OVER, NOT A
   * NEW INSERT.
   *
   * The queue (`inWriteTurn`) makes a clicked Update wait behind an auto-update's
   * write and read the pane — config and target — only when its turn comes, so it
   * writes to the chart the write ahead of it returned and not the one that write
   * replaced. But "no target" decides update-versus-insert just below, and the
   * write ahead can end by clearing the target with the chart still on the slide:
   * lost its settings, swapped, duplicated, redrawn untagged. The click then fell
   * through to the new-chart branch and put a SECOND copy next to it (26 shapes
   * and two tagged charts where there had been 13 and one), over the note that
   * explained what the first write had done, with the button reading "Insert into
   * slide". The timer got its own guard for exactly this (`maybeAutoUpdate`);
   * a click that was already queued had none.
   *
   * Nothing is said here: the write ahead ended with a note of its own, and it
   * is the one that says why the chart cannot be updated any more. The person
   * presses Insert again if they want a new one.
   */
  if (!asNew && updating && !began) {
    trace("pane", "queued update dropped: the write before it left no chart to update");
    return;
  }
  if (!asNew && began) {
    await updateChartOnSlide(base, began, sizeAtStart);
    return;
  }
  await insertNewChart(base, began);
}

/**
 * The charts in the JSON box for Insert batch: an array, or one config. Text that is not JSON gets Import's
 * "Invalid JSON: ..." note and no charts; the parser's bare message reads as an add-in crash.
 */
function batchConfigsFromBox(): ChartConfig[] | undefined {
  let parsed: unknown;
  try {
    parsed = JSON.parse(readJsonBox());
  } catch (err) {
    noteAboutBoxUntilEdit("Invalid JSON: {error}", "err", { error: err instanceof Error ? err.message : String(err) });
    return undefined;
  }
  return (Array.isArray(parsed) ? parsed : [parsed]) as ChartConfig[];
}

/**
 * Wire the pane's controls. ASYNC since 2026-09-29, and only at the very end.
 *
 * Everything the product needs is wired synchronously, exactly as before — the
 * single `await` is the last statement in the Office branch, loading the Testing
 * panel's chunk. So a user's pane is fully usable at the same moment it always
 * was; what changed is that a pane which asked for the harness finishes a little
 * later than the module's evaluation does.
 *
 * That gap is why `harnessReady` exists. Nothing in the product waits on it.
 */
async function wireInsert() {
  const insertBtn = $("insert") as HTMLButtonElement;
  const insertNewBtn = $("insert-new") as HTMLButtonElement;
  const loadBtn = $("load-selection") as HTMLButtonElement;
  if (isPowerPointHost()) {
    note("");
    insertBtn.disabled = false;
    loadBtn.disabled = false;
    const guard = createGuard(insertBtn);
    // Not through `guard()`: this button must stay live precisely WHILE a
    // guarded action is running, which is the one state guard() disables things
    // in. It queues no host work of its own — it sets a flag the render loops
    // read at their next batch boundary.
    // The button's own "Stopping…" feedback lives with the strip — see
    // `onStopRequested`.
    onStopRequested(requestStop);
    insertBtn.addEventListener(
      "click",
      guard(() => doInsert(false)),
    );
    insertNewBtn.addEventListener(
      "click",
      guard(() => doInsert(true)),
    );
    loadBtn.addEventListener("click", guard(doLoadSelection));
    $("selection-banner-load").addEventListener("click", guard(doLoadSelection));
    // Explode needs the same host surface as "Edit selected chart" (it reads the
    // selection's tag), so it lives or dies with the same gate.
    const explodeBtn = $("explode") as HTMLButtonElement;
    explodeBtn.disabled = false;
    explodeBtn.addEventListener("click", guard(doExplode));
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
      guard(() => doSameScale("selection")),
    );
    const batchBtn = $("json-insert-batch") as HTMLButtonElement;
    batchBtn.disabled = false;
    batchBtn.addEventListener(
      "click",
      guard(async () => {
        const configs = batchConfigsFromBox();
        if (!configs) return;
        // A write like any other: it adds slides, and `addSlideForChart` names
        // the one it added by diffing the deck, which another write adding one
        // at the same moment makes unattributable.
        const ran = await inWriteTurn(() => insertChartBatch(configs));
        // Stopped between charts: `guard` posts the stop, and a count here would
        // read as a verdict on a batch that was cut short.
        if (ran.stopped) return;
        /**
         * ONE NOTE, COMPOSED — the fourth instance of this class.
         *
         * These were three sequential `note()` calls into a channel that holds
         * ONE value, so the last write won and every earlier fact was gone.
         * With both a rescue and a degrade only the degraded clause survived,
         * which is the worst of the three outcomes: the rescued charts are
         * exactly the ones "Explode to native shapes" turns back, so the user
         * was steered away from the one control that recovers them.
         * `pane-host-actions.test.ts` already guards that steering from the
         * other direction.
         *
         * `sameScaleNote` is the composer the insert, update and same-scale
         * sites already share — outcome first, one clause per non-zero
         * qualifier, `err` only when something actually degraded or was
         * skipped. The clause keys are prefix-free, so composing them does not
         * say "Inserted" twice.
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
      }),
    );
    wireElementInserts(guard);
    wireAgendaInsert(guard);
    // A call we gave up on may still answer. The run log has it (`withTimeout` traces it); the note keeps the
    // action's own outcome and only an error outcome is added to (`noteLateAnswer`).
    onLateSync(noteLateAnswer);
    /**
     * The Testing panel, loaded ONLY when the pane was opened with `?harness=1`.
     *
     * ── WHAT THIS TAKES OUT OF WHAT A USER DOWNLOADS ────────────────────────
     * Six modules, ~13,400 lines, none of which any user has ever been able to
     * reach: `harness-ui.ts` and the five files imported by it and nothing else
     * in `src/` — `selftest.ts`, `host-probe.ts`, `experiments.ts`,
     * `core/demo.ts` and `crashlog.ts`. Every published build has shipped the
     * project's own test harness to every customer.
     *
     * The static `import { wireHarness } from "./harness-ui"` was the only thing
     * holding them in, which is what yesterday's extraction was for.
     *
     * ── A BUILD FLAG WOULD HAVE BEEN WRONG ──────────────────────────────────
     * `TESTING_UI_NEEDS_OPT_IN`'s comment gives the reason and it applies here
     * with more force: a build flag means the bundle users get is not the bundle
     * the round loop tests, and this project's whole validation rests on those
     * being the same artifact — `round.mjs` refuses to run when HEAD and the
     * deployed stamp differ, for exactly that reason. A dynamic import is the
     * SAME artifact at the same sha, split into two files. One build, one
     * deployment; the driver's manifest asks for the second chunk and a user's
     * never does.
     *
     * ── THROUGH `lazy()`, WHICH EXISTS BECAUSE THIS FAILED ONCE ─────────────
     * A deploy replaces the whole hashed `assets/` directory, and a pane open
     * across one is holding an index that names chunks the server no longer has.
     * The 4:3 leg of the 2026-08-28 cycle died on exactly that, showing the user
     * a raw browser message about a URL. `lazy` turns it into a sentence about
     * reopening the pane. A bare `import()` here would reintroduce the failure
     * unnamed — which is worse than before, because until today nothing on this
     * path could produce it.
     *
     * ── AND IT IS CAUGHT, NOT THROWN ────────────────────────────────────────
     * A pane whose panel would not load is still a working pane: the product's
     * own controls are already wired above. So the note says what happened and
     * `wireInsert` resolves anyway. For the round driver this is the right
     * failure too — `round.mjs` will not find its buttons, and the pane says why
     * rather than looking like a build with no harness in it.
     *
     * PASSED, NOT IMPORTED: that module cannot import this one without closing
     * an ESM cycle — and `test/import-cycles.test.ts` deliberately does not
     * count dynamic imports, so from this line on it could no longer see one.
     * `guard` and `keepDisabled` are this closure's; the other two are module
     * scope. The status strip it also needs is `./status`, which both files
     * import.
     */
    if (harnessWanted) {
      try {
        const panel = await lazy(() => import("./harness-ui"), "the testing panel");
        panel.wireHarness({ guard, keepDisabled, boundedRaster, isWebHost });
        // ONLY NOW. See `revealTestingSection` — the section stays out of the
        // accessibility tree until its buttons have listeners, so the round
        // driver cannot find one it could click into nothing.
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
    // No host, so no panel to wire — and that was true before the panel became
    // a dynamic import too. Showing the section preserves exactly what this
    // branch has always rendered; hiding it here would be a new behaviour
    // smuggled in by a change about bundle size.
    revealTestingSection();
  }
}

// Ribbon deep-link: taskpane.html?kind=waterfall preselects a chart type;
// ?tab=elements opens a tab and ?el=harvey scrolls to that element's card, flashes it and puts the keyboard on its first control
// (the ribbon's "Insert element" menu uses these).
const deepLink = new URLSearchParams(location.search);

/**
 * Does the Testing section have to be asked for, or is it simply there?
 *
 * **THE PRODUCT SHIPS ITS OWN TEST HARNESS IN ITS UI.** The Automation tab's
 * first half is `Testing` — demo deck, self-test, host probe, one experiment,
 * download run log, clean up the last round — and every published build has
 * carried it, ungated, to every user. It is written for the person who runs the
 * round loop, and it reads that way: "the fake host every test runs against",
 * "a full round takes minutes and leaves its slides behind", "clean up the last
 * round". A stranger cannot parse it, and two of those buttons change their
 * document.
 *
 * That is fine for a sideloaded tool and is a problem for a store listing,
 * where a reviewer opens every tab cold.
 *
 * **WHY A URL PARAMETER AND NOT A BUILD FLAG.** A build flag would mean the
 * bundle users get is not the bundle the round loop tests, and this project's
 * whole validation rests on those being the same artifact — `round.mjs` refuses
 * to run when HEAD and the deployed stamp differ, for exactly that reason. One
 * build, one deployment; only the manifest differs. `build-manifest.mjs`
 * already emits more than one manifest, so the harness gets one carrying
 * `?harness=1` and users get one that does not.
 *
 * **HIDDEN, NOT REMOVED.** `hidden` takes the section out of the accessibility
 * tree, which is the tree `round.mjs` searches with `find` — so an un-opted-in
 * pane genuinely cannot be driven — while leaving the nodes in place so the
 * queries app.ts makes at init keep working. Removing the subtree would mean
 * auditing every one of those, for no gain.
 *
 * **ON SINCE 2026-09-29, AND THE CONDITION FOR IT WAS THE DRIVER.** This shipped
 * `false` because flipping it alone would have hidden the section from the round
 * loop too and stopped it. `round.mjs` sideloads `manifest-harness.xml`, which
 * carries `?harness=1` on every task-pane URL, so the loop is unaffected and the
 * flip costs it nothing. The owner's call, made; what a user receives changed
 * with it.
 *
 * **AND SINCE THE PANEL BECAME A DYNAMIC IMPORT, IT DOES UNSHIP IT.** The five
 * modules only `harness-ui.ts` imports — ~13,400 lines — are a separate chunk
 * that a pane without this parameter never fetches. `hidden` is still what stops
 * a user SEEING the section; the import is what stops them downloading it.
 */
const TESTING_UI_NEEDS_OPT_IN = true;
/** Whether this pane is allowed the Testing panel at all. */
const harnessWanted = !TESTING_UI_NEEDS_OPT_IN || deepLink.get("harness") === "1";
if (TESTING_UI_NEEDS_OPT_IN && deepLink.get("harness") !== "1") {
  const testing = document.getElementById("testing-section");
  if (testing) testing.hidden = true;
  // HIDING A CONTROL DOES NOT TURN IT OFF, and the first draft of this gate
  // shipped exactly that trap. `#demo-trace` lives inside the section above,
  // ships `checked`, and `wireInsert` reads `traceToggle?.checked` at boot to
  // call `setTracing(true)` — which reaches `enableExtendedErrorLogging`. So
  // hiding the section would have left verbose tracing ON for every user, with
  // the only switch for it now invisible. `hidden` removes an element from the
  // accessibility tree; it does not uncheck a checkbox.
  //
  // Both halves, because the ORDER is not guaranteed: unchecking handles the
  // case where `wireInsert` has not run yet, and `setTracing(false)` handles
  // the case where it already has. Doing only one of them works by accident of
  // load order, which is the kind of fix that comes back.
  const traceToggle = document.getElementById("demo-trace") as HTMLInputElement | null;
  if (traceToggle) traceToggle.checked = false;
  setTracing(false);
}

/**
 * THE PANEL DOES NOT APPEAR UNTIL ITS BUTTONS WORK.
 *
 * `#testing-section` ships visible in `taskpane.html`, and until 2026-09-29 that
 * was safe: `wireHarness` ran synchronously inside `wireInsert`, so by the time
 * anything could read the DOM the listeners were on. A dynamic import opens a
 * window between the two in which every `demo-*` button is present and inert.
 *
 * THE ONE THAT READS IT IS THE ROUND DRIVER. `round.mjs` finds
 * `Probe, then self-test` BY NAME in the accessibility tree and clicks it; a
 * click in that window does nothing and the round dies as `no-run-button` or,
 * worse, as a run that never started. It has seconds of Playwright round-trips
 * to get there and the chunk is same-origin, so the race is not one you would
 * ever see — and a lost round costs half an hour to notice.
 *
 * So the section is hidden until the panel is wired, which makes "findable"
 * and "works" the same fact. This reuses exactly the mechanism `round.mjs`'s
 * own comment describes — "`hidden` takes the section out of the accessibility
 * tree, which is the tree `round.mjs` searches with `find`" — rather than adding
 * a second signal for the driver to learn.
 *
 * NOT IN THE GATE BLOCK ABOVE, deliberately: that block is the opt-OUT, matched
 * by `test/manifest.test.ts` as a unit, and this is the opposite case.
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

const requestedKind = deepLink.get("kind");
if (requestedKind && CHART_KINDS.some((k) => k.kind === requestedKind)) {
  applyConfig(sampleConfig(requestedKind as ChartKind), null, true, "baseline");
}
// A shared chart link (#c=<base64 config>) reopens the exact chart. Applied
// after ?kind so an explicit link wins. A link damaged on the way (cut short, a full stop or a line break stuck to its end) is
// read after its trailing non-base64 characters are dropped; one that still cannot be read says so, and an empty "#c=" is no link.
if (location.hash.startsWith(CONFIG_HASH) && location.hash.length > CONFIG_HASH.length) {
  try {
    const cfg = JSON.parse(decodeURIComponent(atob(linkPayload(location.hash)))) as ChartConfig;
    // The same shape check as the JSON box and the templates, a config with no kind included (the box takes it as stacked): a link
    // that is no chart says so, in words, and touches nothing. Said again once boot has drawn its first preview, which clears
    // a note that is only about an input; "loaded" goes the same way, or the first preview wipes it before it is read.
    if (refusedShape(cfg, cfg, true)) setTimeout(() => refusedShape(cfg, cfg, true), 0);
    else if (!applyConfig({ ...DEFAULT_SIZE, ...cfg }, null, false, "baseline"))
      setTimeout(() => note("Chart loaded from a shared link.", "ok"), 0);
  } catch {
    // The default chart stays, and the person who followed the link is told it is not the one they were sent.
    setTimeout(() => note("That link could not be read. It may have been cut short when it was copied.", "err"), 0);
  }
}
const requestedTab = deepLink.get("tab");
if (requestedTab) {
  // Match on the dataset value rather than interpolating the parameter into a
  // selector: ?tab=chart"] made querySelector THROW at module top level, which
  // aborted the rest of boot — no build stamp, no size inputs, and no
  // wireInsert(), leaving the Insert button enabled with no click handler.
  // An unknown tab is ignored silently.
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
 * Resolves once the Testing panel has been wired — or once it is settled that it
 * will not be.
 *
 * ── WHY AN EXPORTED PROMISE AND NOT A TEST TWEAK ────────────────────────────
 * The panel's chunk is loaded with `import()`, which resolves in a later
 * microtask than `app.ts`'s own evaluation. So between the module finishing and
 * this promise settling there is a window in which `#demo-insert` exists in the
 * DOM and has no listener — and a click in that window does nothing, silently.
 *
 * `test/pane-state.test.ts` clicks one microtask after boot:
 *
 *     demo.click();
 *     await Promise.resolve();
 *     expect(demo.disabled).toBe(true);
 *
 * which a dynamic import cannot span. There are 66 `demo-*` / `experiment-*`
 * lookups across the two pane test files, and patching them one at a time is
 * this repo's most-repeated defect — the fix that reached all but one call site.
 * One signal every caller waits on is the fix that cannot be half-applied.
 *
 * ── IT RESOLVES ON FAILURE TOO, DELIBERATELY ────────────────────────────────
 * "The harness wiring has been ATTEMPTED" is the useful contract. A rejection
 * would have to be handled by every awaiting caller, and a stale-build failure
 * is already reported where a person can see it — the note. A test that wants to
 * know the panel is really there should assert on the panel.
 *
 * ── AND IT IS ALSO THE DRIVER'S SIGNAL ──────────────────────────────────────
 * `round.mjs` waits for the Testing section in the accessibility tree, which is
 * the same fact from the outside. This is the inside view of it, for anything in
 * the page that needs to know.
 *
 * Starts resolved so that a pane which never reaches `wireInsert` — no Office,
 * and the non-host branch — is not something to wait on forever.
 */
export let harnessReady: Promise<void> = Promise.resolve();

if (typeof Office !== "undefined" && Office.onReady) {
  Office.onReady(() => {
    harnessReady = wireInsert();
    // ASK AGAIN NOW THAT THERE IS AN ANSWER. See `syncHostOnlyButtons`: the
    // module-scope call above ran before `Office.context` existed and disabled
    // both deck-style buttons for the whole session.
    syncHostOnlyButtons();
    // The deck's own style, if it carries one. Fired and forgotten: the pane is
    // usable before it answers, and a host that cannot store one (or a deck
    // that has none) simply leaves the browser's style in force. It re-renders
    // only when there is something to show, so an ordinary load does not flash.
    // WARM FIRST, THEN READ. The first custom-XML call after a pane loads fails
    // on this host and the second works — seven rounds, and the diagnostic probe
    // (always the second call) has answered on every one of them. `#602` tried
    // retrying inside the read and `#603` reverted it: the read's own retry
    // spent the good second call and left the probe third, so the probe stopped
    // answering too. Spending it HERE costs one thrown-away count and leaves the
    // real read as the second call.
    //
    // Still fired and forgotten — the pane is usable before any of this answers.
    void warmCustomXmlSurface()
      .then(() => readDeckStyle())
      .then((style) => {
        if (!style) return;
        styleSources.deck = style;
        // DRAWN, NOT RENDERED. renderPreview arms Auto-update, and this read
        // can land long after a chart was opened: a chart nobody had edited was
        // rewritten with the deck's style, depending only on whether the read
        // or the person's click came first. The pane is learning here, not
        // editing, as when a chart is opened (applyConfig draws with
        // drawPreview for the same reason).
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
