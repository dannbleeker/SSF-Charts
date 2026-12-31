/**
 * Deadlines and settle delays the renderer owns, with the test hooks that shorten them.
 */

/**
 * How long one batch may take before we call the host stalled.
 *
 * A constant, because the batch is: SHAPES_PER_SYNC caps what we hand over at a size the live canvas is known to swallow.
 * Generous, because its only job is to stop an infinite spinner: being late costs a user nothing, being wrong costs
 * them their chart.
 */
export let BATCH_TIMEOUT_MS = 45_000;

/** Test-only: shorten the batch timeout so a stalled-sync scenario is testable. Restore by passing 45_000. */
export function _setBatchTimeoutForTest(ms: number): void {
  BATCH_TIMEOUT_MS = ms;
}

/** How long a write already sent may still answer after a Stop before the pane stops waiting for it. */
export let STOP_GRACE_MS = 10_000;

/** Test-only: shorten the grace after a Stop. */
export function _setStopGraceForTest(ms: number): void {
  STOP_GRACE_MS = ms;
}

/**
 * How long a SELECTION round trip may take.
 *
 * Much shorter than everything else here, deliberately: these calls sit on a click path and each has a cheap "I do not
 * know" answer already (`null` bounds, the live canvas, a cascade), so borrowing `READBACK_TIMEOUT_MS` would leave a
 * user watching "Working…" for 90 s over something the pane can shrug off in 4.
 *
 * The failure this bounds is not an error: on the web these syncs neither resolve nor reject (office-js#3698, and
 * measured on our own build), so no `catch` sees them and Stop cannot break in, as it is checked only between batches.
 */
export let SELECTION_TIMEOUT_MS = 4_000;

/** Test-only: shorten the selection budget so a wedged host is testable. */
export function _setSelectionTimeoutForTest(ms: number): void {
  SELECTION_TIMEOUT_MS = ms;
}

/**
 * How long RUNG ONE of the slide-size ladder may take, and why it is not the budget above.
 *
 * Measured: a successful rung-1 read takes 246-504ms and rung 2's export about 280ms, while a rung-1 stall (a first call
 * meeting a host that has been sitting) never answers; it is a different call from the answer, so waiting longer buys
 * nothing. 1,500 is three times the slowest successful read seen, on a sample of four; falling through costs rung 2's
 * ~280ms.
 *
 * SEPARATE FROM `SELECTION_TIMEOUT_MS` ON PURPOSE: that constant bounds six calls, five of them selection and view work
 * nobody has measured, and a shared budget should not be lowered on a measurement of one of its users.
 */
export let SLIDE_SIZE_TIMEOUT_MS = 1_500;

/** Test-only, and distinct from the selection setter so a test can tell them apart. */
export function _setSlideSizeTimeoutForTest(ms: number): void {
  SLIDE_SIZE_TIMEOUT_MS = ms;
}

/**
 * How long RUNG TWO of the slide-size ladder, the export of the deck's first slide, may take before the ladder moves on.
 *
 * Bounded because of office-js#7015: on the web, a sync carrying `exportAsBase64Presentation` never settles once the
 * export passes about 4MB. Whether a single-slide export does the same is NOT KNOWN; if it does, a large first slide would
 * hang the session's first Insert, as Stop is read only between batches. Measured: every rung-2 answer came within 2,440ms
 * of `slideSize()` beginning (1,500 of it rung 1 timing out), so 5 s cuts no answer seen.
 */
export let SLIDE_EXPORT_TIMEOUT_MS = 5_000;

/** Test-only. */
export function _setSlideExportTimeoutForTest(ms: number): void {
  SLIDE_EXPORT_TIMEOUT_MS = ms;
}

/**
 * How long RUNG THREE, the whole document through the Common API, may take for
 * the handle and for each 4MB slice.
 *
 * A hang guard, not a tuned budget: the one timed rung-3 read took 21.9s for the whole ladder (measured). It rules out
 * the forever of a callback the host never calls.
 */
export let DOCUMENT_FILE_TIMEOUT_MS = 60_000;

/** Test-only. */
export function _setDocumentFileTimeoutForTest(ms: number): void {
  DOCUMENT_FILE_TIMEOUT_MS = ms;
}

/**
 * How long the shape count gets to settle between its two reads.
 *
 * Its own constant, not `REREAD_RETRY_MS` (1.5s, tuned for a different question). Measured, from a group commit to the
 * count that followed: consistent counts took 1058ms at the earliest (median 2403ms), and a stale count was seen as late
 * as 3193ms. Two reads 1.5s apart can both fall inside one lag, agree on the stale number and be marked settled.
 *
 * The ranges OVERLAP, so no fixed wait separates them: this delay is a cheap first filter, not the guarantee. The
 * end-of-round deck inventory is the backstop.
 */
export let COUNT_SETTLE_MS = 4_000;

/** Test-only: a suite cannot spend four real seconds per update. */
export function _setCountSettleDelayForTest(ms: number): void {
  COUNT_SETTLE_MS = ms;
}

/**
 * Slides read per sync in the readback.
 *
 * Paging keeps the items per sync down, and a page that fails costs one page rather than the whole deck. The NUMBER is
 * arbitrary: it is NOT derived from office-js#4272 (a web load of more than ~50 items hangs a sync), which concerns items
 * in one load, driven by shapes and tags, not slides; #4272 is an unreproduced upstream report. 20 has read every deck
 * scanned so far without a short page.
 */
export const READBACK_PAGE = 20;

/**
 * How long PowerPoint may take over any call that is not a batch of shapes (a listing, a slide added, a picture, a page of the repair
 * pass) before the run gives up on it.
 *
 * Generous, and deliberately larger than `BATCH_TIMEOUT_MS`: a page of the repair pass reads twenty slides and their tags, where a draw
 * batch is ten shapes. Its only job is to stop an infinite wait (a host was seen unanswered at 1819 s), and every caller has an honest
 * answer for what it could not read or confirm, so giving up is safe.
 */
export let READBACK_TIMEOUT_MS = 90_000;

/** Test-only: shorten that budget so a stall is testable. */
export function _setReadbackTimeoutForTest(ms: number): void {
  READBACK_TIMEOUT_MS = ms;
}

/**
 * The current readback budget, for callers with a SHORTER one: they cap against this, so a test that shortens it is not
 * out-waited by a hard-coded number.
 */
export const readbackTimeoutMs = (): number => READBACK_TIMEOUT_MS;

/**
 * How long the deck-style READ is given, which is not the readback budget.
 *
 * Measured: the read either answers in under a second (428ms, then three more clicks well inside a second) or,
 * intermittently, never answers while the host goes on serving other calls (twice, on rounds that also had a host crash
 * or a browser death; a hypothesis, not a finding). A 90s wait would buy nothing and cost twice: the pane-load caller
 * holds a `PowerPoint.run` context open on EVERY load, and `style-from-deck` makes a person wait that long. Ten seconds
 * is ~23x the observed success and still fails fast; it is not tightened on one healthy sample.
 *
 * Both callers degrade safely when it expires (the pane keeps the browser's style, the button invites a retry).
 * `PW_DECK_STYLE_TIMEOUT_MS` overrides it.
 */
export const deckStyleTimeoutMs = (): number => Number(globalThis.process?.env?.PW_DECK_STYLE_TIMEOUT_MS) || 10_000;

/**
 * How long to wait for the host to draw a slide, much less than to read one. Measured: a rasterise either answers in
 * about a second or does not answer at all, and PowerPoint on the web has failed it three ways (`GeneralException` at
 * `SlideCollection.getItem`, taking the call and producing nothing, never answering the sync). A 90 s wait on the last
 * once ended with the tab dying on the delete that followed. Capped by the readback budget, not replacing it, so a test
 * that shortens that budget is not out-waited.
 */
export const rasteriseTimeoutMs = (): number => Math.min(20_000, READBACK_TIMEOUT_MS);

/**
 * How long PowerPoint on the web needs after the view or the selection has moved before it will answer the next call.
 *
 * Measured (one machine, one tenant, Chrome 159; docs/WHAT-WE-KNOW.md, "A call straight after a view or selection move gets no answer"):
 * `presentation.setSelectedSlides([id])` and its sync answer in 0.3-0.6 s, and a call issued straight after that answer
 * never answers (6 of 7 tries, also when the slide is already selected; `setSelectedShapes` the same, 1 of 1). By gap:
 * 4 s 3 of 3 fine, 1 s 6 of 6 answered (one threw), 750 ms 14 of 14 fine, 500 ms none hung but 2 of 14 reads threw,
 * 250 ms 1 of 14 threw, 100 ms hung on the sixth move. One second is the shortest gap with no hang in a sample larger
 * than one: a measured edge, not a derived one. See `view-settle.ts`, the only reader.
 */
export let VIEW_SETTLE_MS = underVitest() ? 0 : 1_000;

/**
 * Whether this is a vitest run. A suite's fake host has no view to settle, and the pane suites re-import every module
 * (`vi.resetModules()`), which gives a test a fresh copy the setup hook never reached. A test of the mechanism turns the
 * wait on with `_setViewSettleForTest`.
 */
function underVitest(): boolean {
  return !!globalThis.process?.env?.VITEST;
}

/**
 * How long a view move that has not answered yet is waited for before it is counted as having happened.
 *
 * A move whose own sync timed out or threw still moved the view, at an unknown moment; the time it was issued plus this
 * is the latest it can have been. Equals the selection budget, the longest any move is given.
 */
export let VIEW_MOVE_GRACE_MS = underVitest() ? 0 : 4_000;

/**
 * Test-only. `settleMs` 0 switches the wait off, as `test/setup.ts` does; a test of the mechanism sets both small.
 */
export function _setViewSettleForTest(settleMs: number, graceMs: number = settleMs * 4): void {
  VIEW_SETTLE_MS = settleMs;
  VIEW_MOVE_GRACE_MS = graceMs;
}
