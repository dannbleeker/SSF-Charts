/**
 * Deadlines and settle delays the renderer owns, with the test hooks that shorten them.
 */

/**
 * How long one batch may take before we call the host stalled.
 *
 * A constant, because the batch is a constant: SHAPES_PER_SYNC caps what we
 * hand over at a size the live canvas is known to swallow, so there is nothing
 * left for the budget to scale WITH. (This was briefly a function of the shape
 * count — a flat 20s had killed a 40-shape chart at almost exactly the moment
 * it would have finished. Chunking made that whole question moot: the fix was
 * never a bigger number, it was a smaller batch.)
 *
 * Generous, because its only job is to stop an infinite spinner. Being late
 * costs a user nothing; being wrong costs them their chart.
 */
export let BATCH_TIMEOUT_MS = 45_000;

/**
 * Test-only: shorten the batch timeout so a stalled-sync scenario is testable
 * inside a normal vitest run. Production callers never touch it; the default is
 * the 45s ceiling above. Restore by passing 45_000 back in.
 */
export function _setBatchTimeoutForTest(ms: number): void {
  BATCH_TIMEOUT_MS = ms;
}

/**
 * How long a SELECTION round trip may take.
 *
 * Much shorter than everything else here, and deliberately so. These calls sit
 * on a click path, they each have a cheap "I do not know" answer already
 * (`null` bounds, the live canvas, a cascade), and a real host stopped
 * answering them twice at ninety seconds and once at ten. Ninety is
 * `READBACK_TIMEOUT_MS`, the budget for a twenty-slide repair page; a question
 * about one shape borrowing it means a user watches "Working…" for a minute and
 * a half over something the pane can shrug off in four seconds.
 *
 * The failure this bounds is not an error. On the web these syncs neither
 * resolve nor reject — office-js#3698 and the wedge measured on this project's
 * own build — so no `catch` can see them, `finally` never runs, and Stop cannot
 * break in because it is checked at batch boundaries this never reaches.
 */
export let SELECTION_TIMEOUT_MS = 4_000;

/** Test-only: shorten the selection budget so a wedged host is testable. */
export function _setSelectionTimeoutForTest(ms: number): void {
  SELECTION_TIMEOUT_MS = ms;
}

/**
 * How long RUNG ONE of the slide-size ladder may take, and why it is not the
 * budget above.
 *
 * Rung 1 times out in almost every round that reads a slide size — 162 of 163
 * in the archive to 2026-08-29 — and always for the full four seconds. That
 * looked like the price of the answer until the rungs were timed, and they say
 * otherwise:
 *
 *     a SUCCESSFUL rung-1 read      246-504ms   (rounds 297-303)
 *     rung 2's export               ~280ms      (round 301, in the same call)
 *     the stall                     4,000ms flat
 *
 * `ms` counts from `slideSize()`'s own entry, so a read that traced 270ms is
 * not the call that waited 4,000 — **the stall and the answer are different
 * calls**, and the bound is not what buys the answer. It is paid by a first
 * call meeting a host that has been sitting. Round 300, run seconds after a
 * crash-recovery reload, had no stall at all and read the size in 138ms.
 *
 * SEPARATE FROM `SELECTION_TIMEOUT_MS` ON PURPOSE. That constant bounds six
 * calls and five of them are real selection and view work — the selection's
 * bounds, what is on the slide, which slide is showing, looking away, putting
 * the view back. Nothing here has measured any of those, and lowering a shared
 * budget on a good measurement of one of its users is the `UPDATE_SHARE_LIMIT`
 * mistake this repo already records.
 *
 * 1,500 rather than 1,000: three times the worst successful read yet seen, on
 * a sample of four. Falling through costs rung 2's ~280ms, so the worst case
 * becomes about 1.8s against today's 4.28s. Every round now traces `ms` on all
 * four rungs, so this can be lowered against a real distribution later rather
 * than guessed at twice.
 */
export let SLIDE_SIZE_TIMEOUT_MS = 1_500;

/** Test-only, and distinct from the selection setter so a test can tell them apart. */
export function _setSlideSizeTimeoutForTest(ms: number): void {
  SLIDE_SIZE_TIMEOUT_MS = ms;
}

/**
 * How long RUNG TWO of the slide-size ladder, the export of the deck's first
 * slide, may take before the ladder moves on.
 *
 * It had no deadline at all, and office-js#7015 is a reason to want one: on
 * the web, a sync carrying `exportAsBase64Presentation` never settles once the
 * export passes about 4MB, whatever the content or the slide count. Whether a
 * single-slide export does the same is NOT KNOWN. If it does, a deck whose
 * first slide is a large photo hung the session's first Insert for good,
 * because this rung runs whenever rung 1 has not answered in its 1.5s, which
 * is most sessions, and Stop is only read between batches.
 *
 * Five seconds against the archive: from rounds 450 on, every rung-2 answer
 * came at most 2,440ms after `slideSize()` began, 1,500 of which were rung 1
 * timing out, so the export itself took under a second. A bound five times
 * that cuts no answer the archive has seen.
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
 * A hang guard, not a tuned budget: the one timed rung-3 read in the archive
 * took 21.9s for the whole ladder, and a slow answer is still an answer. What
 * it rules out is the forever, which a callback the host never calls was.
 */
export let DOCUMENT_FILE_TIMEOUT_MS = 60_000;

/** Test-only. */
export function _setDocumentFileTimeoutForTest(ms: number): void {
  DOCUMENT_FILE_TIMEOUT_MS = ms;
}

/**
 * What each slide's shape count is RIGHT NOW, settled, in a context of its own.
 *
 * Its own context on purpose, and the reason is written down twice already in
 * this file: a `getCount()` queued in the same sync as the adds returns the
 * count from BEFORE them. `insertSlidesFromPptx` takes its before-and-after the
 * same way, for the same reason — "a host that silently drops the call reports
 * no error, and the delta is the only evidence either way".
 *
 * Best-effort. A count that cannot be taken is `undefined` and the reading that
 * needed it is simply not reported; nothing here may cost an update.
 */
/**
 * How long the shape count gets to settle between its two reads.
 *
 * ITS OWN CONSTANT, and measured rather than borrowed. This used
 * `REREAD_RETRY_MS`, which is 1.5s and is tuned for a different question — how
 * long a short collection read needs before it is worth asking again.
 *
 * Timing the archive says 1.5s is not enough here. Taking the gap between a
 * `grouped the chart's shapes` line and the count that followed it, across every
 * round that carries both:
 *
 *     consistent              n=49  min 1058ms  median 2403ms
 *     stale, deck disagreed   n=10  min 1278ms  median 1395ms  MAX 3193ms
 *
 * A count taken 3.2 seconds after a group commit was still stale. Two reads
 * 1.5s apart therefore both fit inside one lag, agree on the stale number, and
 * the reading is marked settled — which is exactly what round 086's chart 8/8
 * did.
 *
 * The two ranges OVERLAP, so no fixed wait separates them: a consistent read has
 * been seen at 1058ms and a stale one at 3193ms. This delay is a cheap first
 * filter, not the guarantee. The end-of-round deck inventory is the backstop,
 * and it costs nothing because the round already collects it.
 */
export let COUNT_SETTLE_MS = 4_000;

/** Test-only: a suite cannot spend four real seconds per update. */
export function _setCountSettleDelayForTest(ms: number): void {
  COUNT_SETTLE_MS = ms;
}

/**
 * Slides read per sync in the readback.
 *
 * THE REASON THIS COMMENT USED TO GIVE WAS ON THE WRONG AXIS. It read "kept
 * modest to stay clear of the web >50-item load ceiling (office-js#4272)". That
 * issue was read directly on 2026-09-05 and it is not about slides: its words
 * are "Whenever there are items more than 51 items to be loaded in the load
 * function, context.sync hangs", and its repro loads
 * `slides.items.shapes.items...tags.items` against "more than 50 items in the
 * slide". The threshold is ITEMS IN ONE LOAD, driven by shapes and tags. This
 * constant bounds SLIDES per sync and places no bound at all on shapes per
 * sync, so it never implemented the protection it claimed: twenty slides
 * holding ten shapes each is two hundred items in one load.
 *
 * Paging is still right, and for a plainer reason — fewer slides per sync is
 * fewer items per sync, and a page that fails costs one page rather than the
 * whole deck. What is arbitrary is the NUMBER: 20 is not derived from 50 and
 * never was. Left at 20 because it has read every deck this project has ever
 * scanned without a short page, and moving it on no evidence would be trading a
 * number that works for one that merely sounds better.
 *
 * Worth knowing about #4272 before leaning on it again: open since 2024-03-19,
 * ZERO comments, no Microsoft reply, no reproduction by anyone, still labelled
 * `Needs: attention`. It is a lead, not a finding.
 */
export const READBACK_PAGE = 20;

/**
 * How long one repair-pass page may take before the run gives up on it.
 *
 * The drawing phase has had a per-batch bound since the first stalled host;
 * everything AFTER it — grouping, tagging, the readback, the repair — had none
 * at all. 75 of this file's 79 syncs were unbounded, and the four that were not
 * are all in the insert path. A run that got past drawing could therefore sit
 * forever on a single unanswered sync with nothing to break the wait: observed,
 * at 1819 seconds and climbing, on a deck run that had to be abandoned by
 * closing the tab.
 *
 * Generous, and deliberately larger than `BATCH_TIMEOUT_MS`: a page here reads
 * twenty slides and their tags, where a draw batch is ten shapes. Its only job
 * is to stop an infinite wait, not to police a slow host — and every caller
 * already has an honest answer for a page it could not read ("unread",
 * "undetermined", "unmeasured"), which is why abandoning one is safe.
 */
export let READBACK_TIMEOUT_MS = 90_000;

/** Test-only: shorten the repair-pass page budget so a stall is testable. */
export function _setReadbackTimeoutForTest(ms: number): void {
  READBACK_TIMEOUT_MS = ms;
}

/**
 * The current default budget, for callers that want a SHORTER one.
 *
 * A caller with its own budget must not out-wait this one — a hard-coded ten
 * seconds is shorter than ninety in production and much longer than the
 * milliseconds a test shortens this to, which would make a bounded wait
 * untestable at exactly the site that needed bounding.
 */
export const readbackTimeoutMs = (): number => READBACK_TIMEOUT_MS;

/**
 * How long the deck-style READ is given, which is not the readback budget.
 *
 * ROUNDS 089 AND 090, BOTH: `reading the deck's style` consumed its entire
 * 90-second budget and never answered, while the host went on serving other
 * calls THROUGHOUT the wait.
 *
 * NOT PERMANENT, THOUGH — corrected after rounds 091 and 092, which recorded no
 * deck-style failure at all, and after driving the pane's button by hand: the
 * read answers in 428ms. So it is INTERMITTENT, and the two rounds that hung are
 * the two that also had a host crash and a browser death. That correlation is
 * n=4 and is a hypothesis, not a finding.
 *
 * (This comment first said the host answered "~50ms before" the stall. That read
 * the fields backwards. `idleMs` was -89057: the host answered `listing the
 * deck's slides`, in 44ms, 89 seconds INTO this call's wait. See `stallShape`.)
 *
 * So the 90s buys nothing here and costs twice. The pane-load caller is
 * fire-and-forget, and holds a `PowerPoint.run` context open for a minute and a
 * half on EVERY load for a call that will not answer; `style-from-deck` makes a
 * person wait that long before being told it could not be read.
 *
 * SIZED FROM EVIDENCE NOW. This comment used to say no successful read had ever
 * been observed here, so ten seconds bounded harm rather than fitting a
 * distribution. Measured on the real host on 2026-08-19, after round 092, by
 * driving the pane's own button four times: **428ms**, and three further clicks
 * all answered well inside a second.
 *
 * So the distribution is bimodal — sub-second, or never — which is the shape
 * that makes a timeout easy: ten seconds is ~23x the observed success and still
 * fails fast against a hang. Not tightened further on one measurement; a single
 * sample from a healthy host is not a distribution either.
 *
 * Both callers degrade safely when it expires: the pane keeps the browser's
 * style, the button says it could not read and invites a retry.
 *
 * `PW_DECK_STYLE_TIMEOUT_MS` overrides, so a slow host can be given more without
 * a rebuild.
 */
export const deckStyleTimeoutMs = (): number => Number(globalThis.process?.env?.PW_DECK_STYLE_TIMEOUT_MS) || 10_000;

/**
 * How long to wait for the host to draw a slide, which is much less than how
 * long to wait for it to read one.
 *
 * A rasterise either answers quickly or does not answer. There is no middle:
 * every successful `getImageAsBase64` this project has recorded came back in
 * about a second, and PowerPoint on the web has now failed the same call three
 * different ways across three rounds — `GeneralException` at
 * `SlideCollection.getItem`, then taking the call and silently producing
 * nothing, then (2026-08-06) never answering the sync at all.
 *
 * That last one cost a whole round. It burned the full ninety-second readback
 * budget and the tab died moments later on the delete that followed, taking the
 * run's own report with it — for a scenario whose honest verdict is one word,
 * `skipped`. Waiting ninety seconds buys nothing here and costs everything
 * after it.
 *
 * Capped by the readback budget rather than replacing it, for the reason
 * `readbackTimeoutMs` gives: a fixed number would be longer than the
 * milliseconds a test shortens the budget to, and the wait would stop being
 * testable at the one site that most needed bounding.
 */
export const rasteriseTimeoutMs = (): number => Math.min(20_000, READBACK_TIMEOUT_MS);

/**
 * How long PowerPoint on the web needs after the view or the selection has moved before it will answer the next call.
 *
 * MEASURED 2026-12-22, one machine, one tenant, one day, Chrome 159 (docs/WHAT-WE-KNOW.md, "a call straight after a view move
 * never answers"). `presentation.setSelectedSlides([id])` and its sync answer in 0.3-0.6 s, and a call issued straight after
 * that answer never answers (6 of 7 tries; selecting the slide that is already selected does it too; `setSelectedShapes` the
 * same, 1 of 1). Gap between the answer and the next call: 4 s 3 of 3 fine, 1 s 6 of 6 answered (one threw), 750 ms 14 of 14
 * fine, 500 ms none hung but 2 of 14 reads threw, 250 ms 1 of 14 threw, 100 ms hung on the sixth move. One second is the
 * shortest gap with no hang and no throw in the sample that is not a sample of one, and it is a measured edge, not a derived
 * one: see `view-settle.ts`, which is the only reader.
 */
export let VIEW_SETTLE_MS = underVitest() ? 0 : 1_000;

/**
 * Whether this is a vitest run. The wait above is for a host that has a view to settle; a suite's fake has none, and the pane
 * suites re-import every module (`vi.resetModules()`), which hands a test a fresh copy this file's setup hook never reached.
 * Defaulting to off under vitest is what keeps every one of them from paying a second per view move; a test of the mechanism
 * turns it on for itself with `_setViewSettleForTest`.
 */
function underVitest(): boolean {
  return !!globalThis.process?.env?.VITEST;
}

/**
 * How long a view move that has not answered yet is waited for before it is counted as having happened.
 *
 * A move whose own sync timed out or threw still moved the view, and nothing marks the moment it did; counting it from when it
 * was issued, plus this, is the latest it can have been. The selection budget (4 s) is the longest any move is given.
 */
export let VIEW_MOVE_GRACE_MS = underVitest() ? 0 : 4_000;

/**
 * Test-only. `settleMs` 0 switches the wait off, which is what `test/setup.ts` does: a fake host has no view to settle, so no
 * suite pays for one. A test of the mechanism itself sets both to something small and real.
 */
export function _setViewSettleForTest(settleMs: number, graceMs: number = settleMs * 4): void {
  VIEW_SETTLE_MS = settleMs;
  VIEW_MOVE_GRACE_MS = graceMs;
}
