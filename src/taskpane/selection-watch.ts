import { loadChartFromSelection } from "../render/powerpoint";
import { SeveralChartsSelected } from "../render/several-charts";
import { unrelatedToStop } from "../render/view-settle";
import { setSelectionBanner } from "./selection-banner";
import { sameChart } from "./edit-target";
import { state } from "./pane-state";
import { writeInFlight } from "./write-turn";

/**
 * The selection banner and the bookkeeping behind it: how busy the host is, and
 * the watcher that offers "Edit it" when the user selects a chart.
 *
 * `hostWork` and the in-flight / missed flags are module state and single
 * instances. They live HERE, with the watcher, because finishing host work is
 * what triggers the catch-up read of a selection change that arrived meanwhile.
 */

/**
 * How many pane actions are talking to PowerPoint right now.
 *
 * Broader than `writeInFlight`, which only covers writes and exists to stop
 * two updates racing on the same chart. This one covers EVERY host action —
 * every `guard()`ed click plus the auto-update timer — because one background
 * listener needs to know not to add work of its own while the host is busy.
 * See `onSelectionChanged`.
 *
 * A counter rather than a flag: an action can nest (the demo run drives the
 * same helpers a click does), and a nested `finally` clearing a boolean would
 * declare the host idle while the outer action is still mid-flight.
 */
let hostWork = 0;

/** A selection change arrived while the host was busy and was not acted on. */
let selectionMissed = false;

const hostBusy = (): boolean => hostWork > 0 || writeInFlight();

export function hostWorkStarted(): void {
  hostWork++;
}

export function hostWorkFinished(): void {
  hostWork = Math.max(0, hostWork - 1);
  // Catch up on the selection changes that were dropped while this ran. The
  // banner is the only thing the watcher touches, so dropping events costs
  // nothing as long as the LAST one is honoured — and one read after the run
  // is far cheaper than the dozens the run itself provoked.
  if (!hostBusy() && selectionMissed) {
    selectionMissed = false;
    void refreshSelectionBanner();
  }
}

/**
 * How long the selection watcher gives the host before it stops waiting.
 *
 * Short on purpose, and much shorter than `READBACK_TIMEOUT_MS`. Nothing
 * depends on this read: it decides whether one banner is visible. The default
 * budget is sized for work a user asked for and is waiting on; a background
 * listener that inherits it holds a promise open for a minute and a half over
 * a hint. A real host produced exactly that, twice in one run —
 * `gave up waiting what=reading the selected chart afterMs=90000`, both of them
 * during Same Scale, which is not a selection feature at all.
 */
const SELECTION_WATCH_BUDGET_MS = 4_000;

/** A selection read is already outstanding. */
let selectionReadInFlight = false;

/**
 * The selection moved while that read was out, so its answer is about a selection
 * that has gone. One more read once it is done, for the last change only.
 */
let selectionMovedDuringRead = false;

/** think-cell's "click the chart" feel: watch the slide selection. */
export function watchSelection() {
  try {
    Office.context.document.addHandlerAsync(Office.EventType.DocumentSelectionChanged, () => {
      void onSelectionChanged();
    });
  } catch {
    /* event unavailable on this host */
  }
  // The event tells of changes only: a chart selected before the pane opened is offered as well.
  void onSelectionChanged();
}

/**
 * Decide whether to offer the selected chart — and, far more often, decide not
 * to ask.
 *
 * The event this answers is not only the user clicking a shape. The pane moves
 * the selection itself, constantly: `showSlide` after every insert (that is how
 * `dropShapeSelection` lets go of the chart it just drew),
 * `withSlideDeselected` before every off-screen redraw, `selectShape` in the
 * self-test, and a slide swap on every resilient update. A deck run therefore
 * fires this handler dozens of times, and the old version answered every one of
 * them with an unbounded `PowerPoint.run` — queued behind work the user
 * actually asked for, on a host that was already the bottleneck. Two of those
 * reads were still outstanding ninety seconds later on a real host, on a run
 * that then killed the tab.
 *
 * So: while the pane is working, record that the banner is stale and do
 * nothing. `hostWorkFinished` runs exactly one read afterwards, which is the
 * only one whose answer was ever going to be current anyway.
 */
async function refreshSelectionBanner(): Promise<void> {
  // A READ ALREADY OUT IS ABOUT THE SELECTION BEFORE THIS ONE. This returned and
  // kept nothing, so a click on another chart during a slow read was dropped and
  // the banner went by the chart clicked before it. Kept as one flag, not a
  // queue: only the last selection matters, as in `hostWorkFinished`.
  if (selectionReadInFlight) {
    selectionMovedDuringRead = true;
    return;
  }
  selectionReadInFlight = true;
  selectionMovedDuringRead = false;
  try {
    // The banner is the pane's own read, not part of any action: a Stop pressed while it waits for the view to settle is not its to
    // act on (`unrelatedToStop`), so it finishes and refreshes the banner rather than failing and leaving it stale.
    const found = await unrelatedToStop(() => loadChartFromSelection(SELECTION_WATCH_BUDGET_MS));
    // Shown unless the selected chart IS the one the pane has open — slide and
    // shape id both. This compared the shape id alone, and ids repeat across
    // slides (Duplicate Slide keeps every one), so the copy on the next slide
    // looked like the original and the banner, the pane's only cue that a
    // different chart is selected, stayed hidden over it. Update then went to
    // the first slide's chart with a green "Done." while the user watched the
    // other one not change.
    // Written only when it changes: the banner is a live region, and an identical re-write on every selection
    // event is a DOM mutation a screen reader may announce again.
    const display = found && !sameChart(found.target, state.editTarget) ? "" : "none";
    setSelectionBanner(display === "");
  } catch (err) {
    // Several charts: an answer, and "Edit it" would only refuse, so there is nothing to offer.
    if (err instanceof SeveralChartsSelected) setSelectionBanner(false);
    // Otherwise a hiccup or a deadline. Leave the banner as it is rather than
    // guessing: hiding it loses a true offer, showing it makes a false one.
  } finally {
    selectionReadInFlight = false;
    // Through `onSelectionChanged`, so a pane that started writing meanwhile
    // records it as missed instead of reading over its own work.
    if (selectionMovedDuringRead) {
      selectionMovedDuringRead = false;
      void onSelectionChanged();
    }
  }
}

async function onSelectionChanged(): Promise<void> {
  if (hostBusy()) {
    selectionMissed = true;
    return;
  }
  await refreshSelectionBanner();
}
