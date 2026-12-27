import { loadChartFromSelection } from "../render/powerpoint";
import { SeveralChartsSelected } from "../render/several-charts";
import { unrelatedToStop } from "../render/view-settle";
import { setSelectionBanner } from "./selection-banner";
import { sameChart } from "./edit-target";
import { state } from "./pane-state";
import { writeInFlight } from "./write-turn";

/**
 * The selection banner and the bookkeeping behind it: how busy the host is, and the watcher that offers "Edit it" when the user
 * selects a chart. The module state lives here because finishing host work triggers the catch-up read of a selection change that
 * arrived meanwhile.
 */

/**
 * How many pane actions are talking to PowerPoint right now. Broader than `writeInFlight` (writes only, to stop two updates racing
 * on a chart): it covers EVERY host action, each `guard()`ed click and the auto-update timer, so the background selection listener
 * adds no work of its own while the host is busy (`onSelectionChanged`). A counter, not a flag: actions nest, and a nested `finally`
 * clearing a boolean would declare the host idle while the outer action is still mid-flight.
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
  // Catch up on the selection changes dropped while this ran: only the LAST one matters for the banner, and one read now is far
  // cheaper than the dozens the run provoked.
  if (!hostBusy() && selectionMissed) {
    selectionMissed = false;
    void refreshSelectionBanner();
  }
}

/**
 * How long the selection watcher gives the host before it stops waiting. Short on purpose: only one banner depends on this read, and
 * a background listener on the default budget held a promise open for 90 s on a real host (`gave up waiting what=reading the
 * selected chart afterMs=90000`, during Same Scale).
 */
const SELECTION_WATCH_BUDGET_MS = 4_000;

/** A selection read is already outstanding. */
let selectionReadInFlight = false;

/** The selection moved while that read was out, so its answer is about a selection that has gone: one more read once it is done, for the last change only. */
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
 * Decide whether to offer the selected chart, and far more often, decide not to ask. The event also fires for the pane's own
 * selection moves (`showSlide` after every insert, `withSlideDeselected` before every off-screen redraw, a slide swap on every
 * resilient update), so a deck run fires it dozens of times, and each answer would queue behind the work the user asked for on a host
 * that is already the bottleneck. So while the pane is working it records that the banner is stale and does nothing;
 * `hostWorkFinished` runs exactly one read afterwards, the only answer that was going to be current.
 */
async function refreshSelectionBanner(): Promise<void> {
  // A read already out is about the selection BEFORE this one, so a click on another chart meanwhile is kept: as one flag, not a
  // queue, because only the last selection matters (as in `hostWorkFinished`).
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
    // Shown unless the selected chart IS the one the pane has open, by slide AND shape id: ids repeat across slides (Duplicate Slide
    // keeps every one), so the shape id alone hid the banner over the copy. Written only when it changes: the banner is a live
    // region, and an identical re-write is a DOM mutation a screen reader may announce again.
    const display = found && !sameChart(found.target, state.editTarget) ? "" : "none";
    setSelectionBanner(display === "");
  } catch (err) {
    // Several charts: an answer, and "Edit it" would only refuse, so there is nothing to offer.
    if (err instanceof SeveralChartsSelected) setSelectionBanner(false);
    // Otherwise a hiccup or a deadline: leave the banner as it is, because hiding it loses a true offer and showing it makes a false one.
  } finally {
    selectionReadInFlight = false;
    // Through `onSelectionChanged`, so a pane that started writing meanwhile records it as missed instead of reading over its own work.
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
