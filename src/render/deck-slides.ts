/**
 * Slides of the open deck: listing, counting, adding with retries, and deleting them.
 */
import { isLive, loadedItems, loadedValue, queueNullCheck } from "./office-proxy-read";
import { trace } from "../core/trace";
import { ppRun } from "./host-run";
import { boundedSync, withTimeoutOrVerify } from "./host-deadline";
import { COUNT_SETTLE_MS, READBACK_TIMEOUT_MS, readbackTimeoutMs } from "./host-timing";
import type { SlideThunk } from "./render-types";
import { DEMO_SLOT_TAG, isFurniturePlaceholder, isPlaceholderShape } from "./chart-tags";
import { errorText } from "./office-error-text";
import { supports } from "./host-support";
import { unwinding } from "./view-settle";
import { pauseMs, settleTiming } from "./draw-first";
import { untilStopped } from "./run-stop";

/**
 * How many slide masters the deck holds, or `undefined` if the host will not
 * say.
 *
 * One number, and it decides a product question: whether inserting a generated
 * .pptx quietly adds that file's own master to someone's deck. See the
 * `mastersAfter` reading in `insertSlidesFromPptx`, and `blankLayoutTarget`
 * for why a second master used to be fatal.
 *
 * Its own context, because it is called from a trace after another call has
 * already finished, and it must not be able to fail that call.
 */
export async function masterCount(): Promise<number | undefined> {
  try {
    return await ppRun(async (context) => {
      const masters = context.presentation.slideMasters;
      masters.load("items/id");
      await context.sync();
      return loadedItems(masters)?.length;
    });
  } catch {
    return undefined;
  }
}

/**
 * The blank layout to add a slide with, AND THE MASTER IT BELONGS TO — only ever from the DECK'S OWN master, the last slide's.
 * `undefined` is a real answer: the add is then made with nothing, and the slide inherits (see below).
 *
 * A slide added with no layout inherits the previous slide's — which on a fresh
 * deck is the title slide, so an agenda lands on top of "Click to add title"
 * with the placeholder showing through. We draw every element ourselves and
 * want no placeholders at all. Matched on `type`, not on the name: the name is
 * localised ("Tom" on a Danish master) and matching English would silently do
 * nothing for most of the world.
 *
 * THE MASTER IS RETURNED WITH IT BECAUSE SENDING THE LAYOUT ALONE IS A
 * DOCUMENTED ERROR, and that was this add-in's worst live defect.
 *
 * `AddSlideOptions` says it in as many words:
 *
 *     If no `slideMasterId` is provided, but a `layoutId` is provided, then the
 *     specified layout needs to be available for the default Slide Master ...
 *     Otherwise, an error will be thrown.
 *
 * and the default is "the previous slide's Slide Master". So a layout taken
 * from the FIRST master and sent without its master is only valid while the
 * deck's last slide happens to use that same master. On a one-master deck it
 * always does, and this worked for months. On a two-master deck it need not,
 * and then the add is a server-side error.
 *
 * That is not a theory about a host. Measured over 220 archived rounds,
 * bucketed by the `layouts-readable` probe, on whether the round crashed:
 *
 *     1 master  /  1 layout   @ 16:9     9 of 182   =   5%
 *     2 masters / 12 layouts  @ 16:9     4 of   4   = 100%
 *     2 masters / 12 layouts  @ 4:3     27 of  30   =  90%
 *
 * Hold the deck and the aspect ratio changes nothing; hold the ratio at 16:9
 * and the deck moves it from 5% to 100%. The failure had been filed as "the
 * 4:3 crash" for two weeks. It is the two-master crash, and 4:3 was along for
 * the ride because the 4:3 arm has only ever run on one deck.
 *
 * What the host does with the rejected add is `errorLocalChangeLostSingleUser`
 * — its own ULS says so in 17 crash logs, and it is the only `ErrorName` in the
 * whole corpus. PowerPoint discards the revision, resets undo history and rolls
 * the deck back, which is why the slide is listed twice and then gone, and why
 * `getItemAt(index)` lands past the end. See `docs/BACKLOG.md`.
 *
 * SENDING THE MASTER DOES NOT MAKE A FOREIGN LAYOUT LEGAL (measured on real PowerPoint for the web, 2026-12-23, and it
 * corrects what an earlier round concluded here: "the pair resolves where the layout alone did not"). A deck of two masters,
 * master 0 "Office Theme" (11 layouts, one Blank) used by slide 1 and master 1 "Office Theme" (1 layout, "DEFAULT", type
 * Custom, no Blank) used by the LAST slide, answered:
 *
 *     master 0 + its own Blank layout ........ refused: "InvalidParam passed to Add(options): layoutId must belong to the
 *                                              slide master used for the new slide"
 *     that layout alone ...................... refused
 *     that layout + the last slide's master .. refused
 *     master 0 alone ......................... ok (gives "Title Slide")
 *     master 1 + its layout, that layout alone, master 1 alone, the last slide's own layout + master, and add() with
 *     nothing ................................ all ok, on master 1
 *
 * So the layout must belong to the master the new slide is built on, and that is the last slide's, whatever master is named.
 * The agenda of that deck failed with exactly that text ("Failed: ... layoutId must belong to the slide master used for the
 * new slide"), because the first master carrying a Blank layout was taken when the deck's own had none.
 *
 * So a Blank layout is taken from the deck's own master and from no other. When that master has none, the answer is
 * `undefined`: the add is made with nothing, the slide inherits (the last slide's layout, on its master), and `addSlides` clears
 * the empty placeholders that brings (see `clearInheritedPlaceholders`). A deck with no slides has no last slide: its default is the
 * first master.
 */
export async function blankLayoutTarget(
  context: PowerPoint.RequestContext,
): Promise<{ layoutId: string; slideMasterId: string } | undefined> {
  try {
    const masters = context.presentation.slideMasters;
    masters.load("items/id,items/layouts/items/id,items/layouts/items/type");
    await context.sync();
    const deck = await deckMasterOf(context);
    /**
     * COMPARED ON THE PART BEFORE THE `#`, because one master answers to two
     * names depending on who is asked — the same id-space split this file
     * already carries for slides.
     *
     * Round 377 measured it: the master walked out of `slideMasters` reported
     * `2147483660#2460954070` while the very same master, read through
     * `Slide.slideMaster`, reported `2147483660`. A plain `===` calls those
     * different and reports `matchedTheDeck: false` about a deck that matched
     * perfectly — which it did, and which corrects the claim in `6dfaa4b` that
     * the rejection proved the two differed. They never differed here.
     */
    const masterKey = (id: string | undefined) => String(id ?? "").split("#")[0];
    const items = masters.items;
    // The deck's own master. A host that will not say which one the last slide uses is trusted only when there is one to choose.
    const own = deck.empty
      ? items[0]
      : deck.id
        ? items.find((m) => masterKey(m.id) === masterKey(deck.id))
        : items.length === 1
          ? items[0]
          : undefined;
    const blank = own?.layouts.items.find((l) => l.type === PowerPoint.SlideLayoutType.blank);
    const where = {
      masters: items.length,
      fromMaster: own ? items.indexOf(own) : -1,
      layoutsOnThatMaster: own?.layouts.items.length ?? 0,
      moreThanOneMaster: items.length > 1,
      deckMasterId: deck.empty ? "no slides" : (deck.id ?? "unreadable"),
    };
    if (own && blank) {
      /**
       * WHICH MASTER THIS CAME FROM — the reading that named the defect. Its first appearance on a real host said
       * `masters=2 fromMaster=0 layoutsOnThatMaster=11`, against `1 master(s), 1 layout(s)` on the deck that has never had
       * this problem — which is the whole finding. `matchedTheDeck` is true by construction now (the layout is only
       * ever the deck's own master's); it stays so a trace line reads the same as it always did.
       */
      trace("host", "the layout an added slide will be built from", {
        ...where,
        layoutId: blank.id,
        slideMasterId: own.id,
        matchedTheDeck: deck.id ? true : "unreadable",
      });
      return { layoutId: blank.id, slideMasterId: own.id };
    }
    // NO BLANK LAYOUT ON THE DECK'S OWN MASTER (or no way to tell which master that is): another master's Blank is refused by the
    // host whatever is sent with it, so none is offered. `otherMasterHadBlank` says what the old rule would have picked.
    trace("host", "no blank layout on the deck's own master — the add will inherit", {
      ...where,
      deckMasterKnown: !!own,
      otherMasterHadBlank: items.some(
        (m) => m !== own && m.layouts.items.some((l) => l.type === PowerPoint.SlideLayoutType.blank),
      ),
    });
  } catch {
    /* no master/layout access on this host — fall back to the inherited layout */
  }
  return undefined;
}

/**
 * The master the deck's NEXT slide is built on by default: the last slide's. `empty` is a deck with no slides, which has no last slide
 * and defaults to its first master; an `id` of `undefined` beside `empty: false` is a host that would not say.
 */
async function deckMasterOf(context: PowerPoint.RequestContext): Promise<{ id: string | undefined; empty: boolean }> {
  try {
    const slides = context.presentation.slides;
    slides.load("items/id");
    await context.sync();
    const items = loadedItems(slides);
    if (!items) return { id: undefined, empty: false };
    // THE LOADED ITEM, not a fresh `getItemAt`. A by-index handle on this host is the windowed kind this file spends so much
    // effort on, and it does not reliably carry `slideMaster`; the item the collection already handed back does.
    const last = items[items.length - 1];
    if (!last) return { id: undefined, empty: true };
    last.slideMaster.load("id");
    await context.sync();
    return { id: loadedValue(() => last.slideMaster.id), empty: false };
  } catch {
    return { id: undefined, empty: false };
  }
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
export async function countSlideShapesOnce(ids: string[]): Promise<Map<string, number>> {
  const out = new Map<string, number>();
  try {
    await ppRun(async (context) => {
      const asked = ids.map((id) => ({ id, c: context.presentation.slides.getItemOrNullObject(id).shapes.getCount() }));
      await boundedSync(context, "counting a slide's shapes for the orphan check");
      for (const { id, c } of asked) {
        const n = loadedValue(() => c.value);
        if (typeof n === "number") out.set(id, n);
      }
    });
  } catch {
    /* an instrument that fails is a reading not taken, never a failed update */
  }
  return out;
}

/**
 * The host's own count of what each slide holds — exported for the SCENARIO that
 * needs it, not for the renderer.
 *
 * The position-vs-load question survived four corrections on 2026-08-25 for one
 * reason: nothing recorded what a slide held when an update began. The only
 * proxy available, `priorDrawsOnSlide`, counts what a run's batches happened to
 * record and reports the same slide as 10 and as 42.
 *
 * This is the real reading, and it already existed — used by the orphan check,
 * on slides holding a single grouped chart, which is exactly where occupancy is
 * least interesting. Exporting it lets `same scale across the deck` take the
 * reading where it matters: the first chart's slide, before the run.
 *
 * TAKEN IN THE SCENARIO, NOT THE RENDERER, and that placement is the whole care
 * here. A `getCount()` inside `updateChartsInSlides` would add a sync to the path
 * being timed — the "adding counting sites moves the baseline" hazard this
 * archive has been bitten by — and the number it produced would partly be a
 * measurement of the instrument. From the scenario it costs one call before the
 * run and nothing inside it.
 *
 * Groups count as ONE shape to the host, so this under-represents what a slide
 * holds. It is still a host reading rather than a guess.
 */
export async function slideOccupancy(slideIds: string[]): Promise<Map<string, number>> {
  return (await slideShapeCounts(slideIds)).counts;
}

/**
 * TWICE, AND ONLY WHERE THE TWO AGREE — because one read of this host is not a
 * measurement.
 *
 * Round 084 is the whole reason. Four slides reported growing by 23 shapes; the
 * deck inventory taken at the end of that same round showed each of them holding
 * ONE shape named `PowerChart`, which is what a group is called. Every one of
 * them had logged `grouped the chart's shapes {partial:0, by:"ids"}` 1.3 seconds
 * BEFORE the count was taken, in a sync that had already resolved, from a
 * context that had already closed.
 *
 * The count was 24 — exactly `drewInner`, and 24 rather than 25. That single
 * digit is the diagnosis: the host had caught up with the delete of the old
 * group and with all three draw batches, and not with the `addGroup`. So
 * `getCount()` can lag a commit this code has already awaited, and a single read
 * inside that window invents a chart-sized leak that never happened.
 *
 * A phantom is worse than a gap here. The reading exists to answer whether an
 * update strands shapes, and a false positive sends someone hunting a bug that
 * is not there — which is what this instrument did on its first outing, in the
 * one round it has ever produced a non-zero number.
 *
 * Two reads a settle-delay apart. A slide whose reads disagree used to be
 * dropped entirely — and that threw away the only half that is ever right.
 *
 * MEASURED ACROSS THE ARCHIVE: 76 readings were discarded this way, the deck can
 * adjudicate ALL 76, and
 *
 *     the SECOND read matched the deck's final count   48 times
 *     the FIRST read matched it                         0 times, never once
 *
 * (the other 28 are slides whose count changed again afterwards, where neither
 * read can be checked — not cases where the first was right). The first read is
 * the known-stale one: it is taken before the host has caught up with an
 * `addGroup` it has already committed, which is why it reads 24 where the slide
 * holds 1.
 *
 * So the second read is kept and MARKED as unsettled, rather than thrown away.
 * The pool decides what an unsettled reading is worth; discarding a fifth of the
 * instrument's output — concentrated on exactly the freshly-added slides it
 * exists to measure — was deciding that for it.
 */
export async function slideShapeCounts(
  slideIds: string[],
  settle = false,
): Promise<{ counts: Map<string, number>; unsettled: Set<string> }> {
  const ids = [...new Set(slideIds)].filter(Boolean);
  if (!ids.length) return { counts: new Map(), unsettled: new Set() };
  // The BEFORE reading needs no second opinion: nothing has just been committed
  // for the host to be behind on. Only the after-reading follows an addGroup,
  // and only it pays the delay.
  if (!settle) return { counts: await countSlideShapesOnce(ids), unsettled: new Set() };
  const first = await countSlideShapesOnce(ids);
  await new Promise((r) => setTimeout(r, COUNT_SETTLE_MS));
  const second = await countSlideShapesOnce(ids);
  const counts = new Map<string, number>();
  const unsettled = new Set<string>();
  for (const [id, n] of second) {
    // The second read either way — it is the one the deck has never contradicted
    // in favour of the first. A slide whose reads disagree is KEPT and flagged,
    // so the reader can weigh it instead of never seeing it.
    counts.set(id, n);
    if (first.get(id) !== n) {
      unsettled.add(id);
      trace("update", "a slide's shape count would not settle — taking the second read", {
        slideId: id,
        first: first.get(id) ?? null,
        second: n,
      });
    }
  }
  return { counts, unsettled };
}

/**
 * How many `slides.add()` calls issued by `addSlides` did NOT survive to a
 * settled, fresh-context readback — even after every retry round. This is a
 * DIFFERENT count from `DemoReport.addsIssued − slidesAdded`: that pair
 * measures overall deck-growth shortfall across a whole `insertDemoDeck` run
 * (a retry/fail elsewhere can cancel it out — see the comment on
 * `addsIssued`). `lastAddsLost` instead accumulates only the adds `addSlides`
 * itself confirmed missing at commit time, post-retry — the corruption the
 * fresh verify below exists to catch and recover from. Reset by
 * `insertDemoDeck` at the start of every run; surfaced via
 * `DemoReport.addsLostAtCommit` once the run finishes.
 */
export let lastAddsLost = 0;

/** Forget the previous run's confirmed losses; see above. */
export function resetAddsLost(): void {
  lastAddsLost = 0;
}

/**
 * How many retry rounds `addSlides` gets after the initial add.
 *
 * Was 1, which assumed a dropped `slides.add()` is a one-off. The host this
 * project actually runs on does not behave that way: Presentation_3.pptx lost
 * 10 of 20 adds in a single burst, and a drop rate that high is not something
 * one retry reliably clears — the retry is issued under the same load that
 * caused the drop, so it can be dropped too, and then the run gives up with
 * slides missing and charts drawn onto the wrong ones.
 *
 * Three rounds is cheap in the only case that matters. A round costs one fresh
 * context plus one `slideCount()`, and rounds 2 and 3 only ever run on a deck
 * that is ALREADY short — a healthy insert exits the loop on the first
 * verification and pays for none of them. The bound stays small because the
 * failure it recovers from is transient by hypothesis: if three rounds under
 * three separate contexts all get dropped, the host is not dropping adds under
 * load, it is refusing them, and retrying harder will not change that.
 */
export const MAX_ADD_RETRY_ROUNDS = 3;

/**
 * Append `count` blank slides and return a fresh-proxy thunk for each.
 *
 * By index, off a `getCount()` taken in its OWN sync BEFORE the adds —
 * `slides.add()` always appends to the end, so the new slides are
 * `start .. start+count-1`. The adds then get their own commit sync.
 *
 * The count as seen by THIS context right after that commit sync is not
 * trusted: `getCount()` queued in the SAME sync as the adds returns the
 * PRE-add total on PowerPoint web — the adds are queued but not yet reflected
 * in the count — so a delta assertion there throws "added 0 of N" while the
 * slides are in fact appearing. Instead, once the 2 syncs above land, open a
 * FRESH context (the same settled-read trick as `slideCount()`) and compare
 * its count against `start + count`. PowerPoint on the web silently drops some
 * `slides.add()` calls under load — observed in Presentation_3.pptx, where
 * the deck grew by 10 slides for 20 issued adds — and a fresh context is the
 * only reliable way to see that it happened.
 *
 * A deficit gets up to `MAX_ADD_RETRY_ROUNDS` retry rounds: issue the missing
 * adds in another fresh context and re-verify from a third, repeating while the
 * deck is still short. Each round re-reads the deficit, so a round that lands
 * half the missing slides only re-issues the rest. If the deficit outlives
 * every round (the drop was not transient, or the retries got dropped too),
 * give up — log via `console.warn`, add whatever is still missing to
 * `lastAddsLost`, and return thunks for only the slides that actually landed
 * (fewer than `count`).
 *
 * Also NOT via `slides.items` (a snapshot, stale in the adds' sync — the bug that
 * returned zero new slides) and NOT by loading ids to re-acquire `getItem(id)`
 * (that id is the very thing the web host mis-round-trips).
 */
export async function addSlides(
  context: PowerPoint.RequestContext,
  count: number,
  layout: { layoutId: string; slideMasterId: string } | undefined,
  progress?: { committed: boolean },
): Promise<SlideThunk[]> {
  if (count <= 0) return [];
  const slides = context.presentation.slides;
  const before = slides.getCount();
  await context.sync();
  const start = before.value;
  // The options the adds are made with: dropped for good once the host has refused them (see `addWithoutOptions`).
  let options = layout;
  try {
    for (let i = 0; i < count; i++) slides.add(options ? { ...options } : undefined);
    await context.sync();
  } catch (err) {
    if (!refusedItsOptions(err)) throw err;
    options = undefined;
    await addWithoutOptions(count, start, err, !!layout);
  }
  // A caller whose later step threw can tell "the adds were refused" from "they landed".
  if (progress) progress.committed = true;

  let landed = await slideCount();
  let have = landed - start;
  let deficit = count - have;
  // Every add this add-in makes, traced — not only the ones that go wrong.
  //
  // The 2026-08-09 evening round left 43 slides in the owner's deck and its own
  // log accounted for four of them: the two `handed the host a generated deck`
  // pairs. Every other add came through here and said nothing unless it FAILED,
  // so "36 of these came back empty" could be measured from the deck evidence
  // and attributed to nothing. A record that only speaks up on failure cannot
  // answer "which part of the run made this slide".
  trace("host", "slides added", { requested: count, landed: have, from: start });
  for (let round = 0; deficit > 0 && round < MAX_ADD_RETRY_ROUNDS; round++) {
    const toAdd = deficit;
    await ppRun(async (retryContext) => {
      const retrySlides = retryContext.presentation.slides;
      for (let i = 0; i < toAdd; i++) retrySlides.add(options ? { ...options } : undefined);
      await retryContext.sync();
    });
    landed = await slideCount();
    have = landed - start;
    deficit = count - have;
  }
  if (deficit > 0) {
    lastAddsLost += deficit;
    trace("host", "slide add(s) never landed", { requested: count, lost: deficit });
    console.warn(
      `SSF Charts: addSlides lost ${deficit} of ${count} requested slide${count === 1 ? "" : "s"} — ` +
        `the host dropped the add() and the retry did not recover it. Returning ${have} thunk${have === 1 ? "" : "s"}.`,
    );
  }
  // Confirm the deck really is that long FROM THIS CONTEXT before handing out
  // indices into it. `landed` comes from slideCount(), which opens a context of
  // its own, and the thunks below index the collection in THIS one — so a deck
  // the two contexts disagree about produced `getItemAt(i)` for an `i` the host
  // would not address, and answered with a bare GeneralException from inside the
  // draw. Reading the count here costs one sync against the many the render is
  // about to spend, and it is the only number the thunks are actually indexing.
  const seen = context.presentation.slides.getCount();
  await context.sync();
  const addressable = Math.max(0, seen.value - start);
  const actual = Math.min(have, count, addressable);
  if (actual < Math.min(have, count)) {
    trace("host", "slide count disagreed between contexts", {
      start,
      requested: count,
      countedGlobally: landed,
      countedHere: seen.value,
      handingOut: actual,
    });
  }
  // An add with nothing inherits the last slide's layout, placeholders and all: empty ones are cleared from the slides this add made,
  // and only when the deck grew by exactly what was asked: a different growth means a position may name someone else's slide.
  if (!options && actual > 0 && have === count) await clearInheritedPlaceholders(start, actual);
  else if (!options && actual > 0)
    trace("host", "left the inherited placeholders: the deck grew by other than the slides added", { have, count });
  return Array.from({ length: actual }, (_, i) => () => context.presentation.slides.getItemAt(start + i));
}

/**
 * Whether the host refused `slides.add` for the OPTIONS it was sent: its own words are "InvalidParam passed to Add(options): layoutId
 * must belong to the slide master used for the new slide" (code 5010, `SlideCollection.add`), or an InvalidArgument of the add. A refusal
 * that names a shape or anything else is not this.
 */
function refusedItsOptions(err: unknown): boolean {
  return /Add\(options\)|SlideCollection\.add|layoutId|slideMasterId|slide master|InvalidArgument/i.test(
    errorText(err),
  );
}

/**
 * The adds a host refused for their options, made again with NOTHING: the slide then inherits the last slide's layout on the last
 * slide's master, which the host takes on every deck measured (2026-12-23, see `blankLayoutTarget`).
 *
 * A REFUSED BATCH MAY HAVE ADDED SOME SLIDES, so what is added is what is MISSING from the deck, read in a context of its own: the
 * refused batch's slides count. If the add with nothing is refused as well, or the deck cannot be counted, the error is in words, not the
 * host's text (that is in the trace).
 */
async function addWithoutOptions(count: number, start: number, refused: unknown, hadOptions: boolean): Promise<void> {
  const said =
    "PowerPoint refused to add a slide to this deck, with a layout and without one. Check the deck for slides that were added, then try again.";
  trace("host", "slides.add was refused for its options", { hadOptions, error: errorText(refused) });
  if (!hadOptions) throw new Error(said);
  try {
    const landed = Math.max(0, (await slideCount()) - start);
    const missing = count - landed;
    trace("host", "adding again with no layout: the refused batch left some slides", { landed, missing });
    if (missing <= 0) return;
    await ppRun(async (retryContext) => {
      for (let i = 0; i < missing; i++) retryContext.presentation.slides.add();
      await retryContext.sync();
    });
  } catch (err) {
    trace("host", "the add with no layout failed too", { error: errorText(err) });
    throw Object.assign(new Error(said), { cause: err });
  }
}

/**
 * Remove the EMPTY placeholders an inherited layout brought onto the slides an add with no layout just made (a title, a body): an
 * agenda or a chart is drawn over them and they would show under it, and a slide holding them does not read as blank. Never the date,
 * footer and slide-number placeholders (addressing the date one on the web rejects the whole sync, `isFurniturePlaceholder`), and
 * NEVER ONE THAT HOLDS TEXT: the slides are named by position, so one a co-author or the person added in the second between the count
 * and the add is what a position can name, and its typed title is theirs. Called only when the add made exactly the slides asked for
 * (`addSlides`), so a position that may be someone else's is not touched at all. The text is read before anything is deleted: one more
 * round trip, only on a deck with no Blank layout and only when a slide shows a placeholder to clear. Best effort and in a context of its
 * own: a host that refuses leaves the placeholders, which is what an inherited layout always did.
 */
async function clearInheritedPlaceholders(start: number, n: number): Promise<void> {
  try {
    const removed = await ppRun(async (c) => {
      const lists = Array.from({ length: n }, (_, i) => c.presentation.slides.getItemAt(start + i).shapes);
      for (const shapes of lists) shapes.load("items/type,items/name");
      await c.sync();
      const empty: PowerPoint.Shape[] = [];
      for (const shapes of lists)
        for (const shape of loadedItems(shapes) ?? [])
          if (isPlaceholderShape(shape) && !isFurniturePlaceholder(shape)) empty.push(shape);
      if (!empty.length) return 0;
      for (const shape of empty) shape.textFrame.textRange.load("length");
      await c.sync();
      // Only a length read back as exactly 0 clears a placeholder: text, or a host that would not say, keeps it.
      const clear = empty.filter((shape) => loadedValue(() => shape.textFrame.textRange.length) === 0);
      for (const shape of clear) shape.delete();
      if (clear.length) await c.sync();
      if (clear.length < empty.length)
        trace("host", "kept the placeholders that hold text", { kept: empty.length - clear.length });
      return clear.length;
    });
    if (removed) trace("host", "cleared the placeholders an inherited layout brought", { slides: n, removed });
  } catch (err) {
    trace("host", "could not clear the placeholders an inherited layout brought", { error: errorText(err) });
  }
}

/** The current slide count, read in its own settled sync (reliable on web). */
export async function slideCount(): Promise<number> {
  return ppRun(async (context) => {
    const c = context.presentation.slides.getCount();
    await boundedSync(context, "counting the deck's slides", READBACK_TIMEOUT_MS);
    // No safe default here, deliberately. Every caller uses this to measure a
    // delta — slides added, slides lost, pages to scan — and a fabricated 0
    // would read as "the deck is empty", which is an answer that gets acted on.
    // Not knowing has to stay distinguishable from knowing.
    return c.value;
  });
}

/**
 * Wait the settle the count reads use, for a caller whose answer has to be taken
 * again afterwards (a scenario that read the deck straight after deleting from it).
 */
export async function settleCountReads(): Promise<void> {
  await new Promise((r) => setTimeout(r, COUNT_SETTLE_MS));
}

/**
 * `slideCount()`, re-read once after a settle when it comes back SHORT.
 *
 * THIS HOST REPORTS SLIDES LATE, and that is a different failure from refusing
 * to answer. Round 297: two inserts of two slides each, the first reporting
 * `landed: 0` for slides that did land, and `slideCount()` answering 5 when the
 * deck held 7. Every value was a real reading; the deck simply had not caught
 * up. `unread` was 0 throughout — nothing was refused.
 *
 * A caller that sizes a range from that count then examines half the slides it
 * asked about and draws a confident conclusion from the wrong population, which
 * is exactly what stopped a whole cycle.
 *
 * The remedy is the one `slideShapeCounts` already applies to shape counts for
 * the same host behaviour: read, wait `COUNT_SETTLE_MS`, read again. Only when
 * the first read is short, so a healthy run pays nothing.
 *
 * Returns whatever the second read says, short or not — deciding what a
 * persistent shortfall MEANS belongs to the caller, which knows what it asked
 * the host for.
 */
export async function settledSlideCount(atLeast: number): Promise<number> {
  const first = await slideCount();
  if (first >= atLeast) return first;
  trace("host", "the deck's count came back short — re-reading after a settle", {
    counted: first,
    wanted: atLeast,
    settleMs: COUNT_SETTLE_MS,
  });
  await new Promise((r) => setTimeout(r, COUNT_SETTLE_MS));
  const second = await slideCount();
  trace("host", "the deck's count after a settle", { first, second, wanted: atLeast });
  return second;
}

/** Every slide id in the deck, in order — or undefined if the host would not list them. */
export async function deckSlideIds(): Promise<string[] | undefined> {
  return slideIds();
}

/**
 * The scratch slide's id as the deck lists it NOW, without adding anything.
 *
 * The id `addScratchSlide` hands back is real when it is captured and stops
 * resolving later. Round 253 measured what that costs: 61 of 64 scratch
 * replacements happened because `getItemOrNullObject(<held id>)` answered
 * `isNullObject: true`, and the clean-up then found 107 slides in a deck that
 * started with one — `returned: 0, swept: 107`, every one of them removed by
 * POSITION because delete-by-id recovered none.
 *
 * The two id lists in that trace are not near-misses, they are different
 * spaces: the run held `4123571114#123571113` while the deck listed
 * `256#2587447327`. So the slide is there and the host is not lying when it
 * says the held id names nothing.
 *
 * `slides.add()` APPENDS — the same fact the sweep already relies on — and the
 * probe is the only thing in a round that adds slides, so the last slide in the
 * deck IS the scratch slide. Reading its id back costs one listing where the
 * alternative costs a slide add on a host that takes 0.2-4.0s to do one, and
 * leaves another slide behind for the sweep.
 *
 * Returns undefined when the deck will not list, or when it holds nothing the
 * run could have added — a deck of one slide has no scratch slide in it, and
 * claiming the user's own slide as scratch is the one mistake worth more than
 * every add this saves.
 */
export async function scratchSlideIdByPosition(deckAtStart: number): Promise<string | undefined> {
  const ids = await slideIds();
  if (!ids || ids.length <= Math.max(0, deckAtStart)) return undefined;
  return ids[ids.length - 1];
}

/**
 * Append a blank slide and return its id, or null if it did not land.
 *
 * Exists so `withSlideDeselected` has somewhere to look on a deck that offers
 * nowhere. Verified the way `addSlides` verifies: a settled `slideCount()` in a
 * fresh context, because a count queued in the add's own sync reports the
 * PRE-add total on PowerPoint web, and because the web host drops `slides.add()`
 * outright under load. A scratch slide that did not land must report null
 * rather than hand back an id nobody can select or delete.
 *
 * The id is found by DIFFING the deck's ids before and after, from contexts
 * either side of the add, and then proved by resolving it once more.
 *
 * Both of those replaced weaker steps, and a real host is why. The first
 * version counted slides and read `getItemAt(count - 1).id` — "the last slide
 * is the one I just made". That is an assumption about where `slides.add()`
 * puts a slide, made by a function whose whole output is later passed to
 * `deleteSlideById`; if the host ever appends anywhere but the end, this hands
 * back one of the user's own slides to be deleted. A diff cannot make that
 * mistake: it names a slide that was not in the deck a moment ago.
 *
 * The second version stopped at reading the id, and the id was the problem. A
 * real PowerPoint on the web answered thirteen of fourteen host-probe questions
 * with "the host would not resolve the scratch slide" — the same id, read this
 * way, resolved once and then never again. Reading an id is not the same as
 * having a usable handle on a slide, and the only way to tell the two apart is
 * to go back and ask.
 *
 * **Position is back, and the warning above still stands — read both.** The
 * diff alone stopped being enough: this host renumbers an existing slide when
 * it appends one, so the deck grows by exactly ONE while TWO ids read as new,
 * eleven times across five rounds with no exception. The diff then names two
 * candidates, cannot choose, and refuses — which cost the probe's whole second
 * pass on 2026-08-10.
 *
 * So the fallback claims the LAST slide, and it is not the first version
 * returning. That one asked position ALONE, which is the thing this comment
 * warns about. This one may only claim a slide the diff has already proved was
 * not in the deck a moment ago, and only when the deck grew by exactly one — so
 * a host that appends somewhere other than the end hands back nothing rather
 * than one of the user's slides. `test/host-probe.test.ts` arms
 * `renumbersOnAdd` and `addsAtFront` together to prove that second half: drop
 * the freshness check and the probe deletes a slide it never added.
 *
 * `budgetMs` bounds the add for callers who cannot afford the default. The
 * probe is one: `READBACK_TIMEOUT_MS` is ninety seconds, sized for a
 * twenty-slide repair page, and a per-question budget of eight seconds means
 * nothing while the slide the question needs can take ninety on its own. One
 * question on 2026-08-10 took 95.6 seconds against that eight-second budget.
 * Measured, the choice is easy: successful adds in that run ran 0.21s to 4.0s
 * and failures took the full ninety, so the two are nowhere near each other.
 */
export async function addScratchSlide(
  budgetMs?: number,
  /**
   * Called for a slide this run added, could not use, and could not take back
   * out — i.e. one it has LEFT BEHIND.
   *
   * The clean-up sweep deletes by position and clamps at "no more than this run
   * added", so its notion of what this run added has to include every slide the
   * run put in the deck — including the ones it then refused to use. It did not:
   * a slide that lands and will not resolve is removed here, and when that
   * removal fails (which on this host is every time — delete-by-id cannot work)
   * the function returns null and the caller never hears the id. The 2026-08-11
   * round left exactly two slides behind for that reason: the deck grew by 70
   * while the run could account for 68, so the clamp correctly refused the
   * other two.
   *
   * Reported here rather than in the return value because the return value
   * means "an id you may use", and these are precisely the ids you may not.
   * They are still slides this run created and left in the deck, which is the
   * question the sweep is asking.
   */
  onAdded?: (id: string) => void,
  /**
   * Called for a slide that LANDED and could not be named.
   *
   * Separate from `onAdded` because there is no id to give — that is the whole
   * condition. The clean-up needs the COUNT regardless: its positional sweep
   * clamps at "no more than this run added", and a slide nobody counted is one
   * the clamp will refuse to remove. See the `!id` branch for the measurement
   * that found this.
   */
  onLeftBehindUnnamed?: () => void,
): Promise<string | null> {
  try {
    const before = await slideIds();
    // Bounded, and then ASKED — the same treatment the other three slide-adds
    // in this file get, and the only one that was missing it.
    //
    // office-js#1650 verbatim: "the promise doesn't resolve, although the slide
    // still gets added successfully". A raw `await context.sync()` here hangs
    // `runHostProbes` forever on a host that does that, and the whole promise
    // of the answer sheet is that it comes back from a host that is
    // misbehaving. Nothing is lost by not waiting: the before/after id diff
    // below is what names the slide, and it never trusted the promise anyway.
    await withTimeoutOrVerify(
      ppRun(async (context) => {
        const layout = await blankLayoutTarget(context);
        context.presentation.slides.add(layout ? { ...layout } : undefined);
        try {
          await context.sync();
        } catch (err) {
          // The options were refused (see `addWithoutOptions`): one more try with nothing, in a context of its own.
          if (!layout || !refusedItsOptions(err)) throw err;
          trace("host", "scratch slide: the add was refused for its options, adding with none", {
            error: errorText(err),
          });
          await ppRun(async (retry) => {
            retry.presentation.slides.add();
            await retry.sync();
          });
        }
      }),
      budgetMs ?? readbackTimeoutMs(),
      "adding a scratch slide",
    );
    const after = await slideIds();
    // A host that will not list its slides cannot be diffed. Nothing was
    // necessarily lost — the add may well have landed — but nothing here can
    // name what landed, and a scratch slide nobody can name is litter.
    if (!before || !after) {
      trace("host", "scratch slide: the deck would not list its slides", { before: !!before, after: !!after });
      return null;
    }
    const known = new Set(before);
    const fresh = after.filter((id) => !known.has(id));
    // Exactly one new slide, or give up. None means the host swallowed the add;
    // more than one USED to mean something else was adding slides at the same
    // time, and neither case leaves a slide this function can claim to own —
    // deleting one later would then delete the user's work.
    //
    // On this host "more than one" means something else entirely, and it is
    // common. One id has to leave the list for the arithmetic to add up:
    // appending a slide makes this host RENUMBER an existing one. Nothing else
    // is adding slides — the probe is the only caller — so refusing both cost
    // the question and left the slide behind anyway. On 2026-08-10 it took the
    // probe's whole second pass: three attempts, five questions never re-asked.
    //
    // THE ORIGINAL SEVEN OBSERVATIONS SAID "always exactly two", and they were
    // everything there was: this comment was written on 2026-08-10 in 6f9ee01,
    // and `git ls-tree 6f9ee01 rounds/` is empty — the round archive did not
    // exist yet. 119 events across 63 archived rounds now say otherwise:
    //
    //   fresh=2   97 events   deck before: min 3,  median 12, max 77
    //   fresh=3   22 events   deck before: min 16, median 77, max 95
    //
    // So ONE APPEND IN FIVE RENUMBERS TWO, and the churn scales with the deck:
    // the two populations barely overlap, and every one of the original seven
    // was taken at before=3..37 — small decks, where fresh=3 is nearly absent.
    // The honest rule is "at least one id leaves the list, more on a big deck",
    // not "exactly one".
    //
    // Nothing below branches on the count, so this is a correction to what the
    // host DOES rather than to what the code does. It matters because the next
    // person to reason about delete-by-id here will reason from this paragraph.
    // `poolIdChurn` reads the trace line so the numbers stay current.
    //
    // So claim by POSITION rather than by set difference, and only in the case
    // the evidence actually covers. `slides.add()` APPENDS, so the slide we just
    // added is the last one; a renumbered pre-existing slide keeps the place it
    // always had. Requiring the deck to have grown by exactly one, and the last
    // id to be one of the new ones, is a stricter test than "pick a fresh id"
    // and strictly safer than the old rule in the direction that matters —
    // it never claims a slide that was already in the deck.
    let id = fresh.length === 1 ? fresh[0] : undefined;
    if (!id && after.length - before.length === 1) {
      const last = after[after.length - 1];
      if (!known.has(last)) {
        id = last;
        trace("host", "claimed the appended slide though the id list churned", {
          before: before.length,
          after: after.length,
          fresh: fresh.length,
        });
      }
    }
    if (!id) {
      // GREW BUT UNNAMEABLE IS NOT "DID NOT LAND", AND THE DIFFERENCE IS A LEAK.
      //
      // This branch is reached when the id diff cannot pick out which slide
      // arrived, and that happens for two completely different reasons while
      // reporting one of them for both: the add genuinely failed, or the add
      // worked and this host will not say which slide it was — the same
      // renumbering that makes delete-by-id useless here.
      //
      // In the second case a slide sits in the deck that the run has no record
      // of, because `onAdded` fires only on the branch below. The clean-up's
      // sweep clamps at "no more than this run added", so a slide it was never
      // told about is one it will not remove.
      //
      // Measured rather than reasoned: logging the deck either side of every
      // call in one run showed two of fifteen adds grow the deck by one, return
      // null, and report nothing. It is very likely also the already-recorded
      // "the deck grew by 70 while the run could account for 68" — the clamp was
      // right, and the count it clamped was two short.
      // HOW MANY LANDED, not whether any did. This reported ONE per event, and
      // the deck has never once grown by one here: across the archive the
      // `after - before` histogram for this branch is `{2: 10}` — ten events in
      // nine rounds, every one of them two slides.
      //
      // The comment above cites a 2026-08-11 measurement of "grow the deck by
      // one", and the inference drawn from it — one event, one slide — is what
      // went stale. `unnamedLeftBehind` feeds the sweep clamp, so an undercount
      // there is the clamp declining to remove a slide this run added: round 085
      // planned `count: 102` against a deck that had grown by 103, and shipped
      // the remainder. Its own inventory carries `257#3837665135` with zero
      // shapes, listed in `newSlides` — ours, blank, and left in the deck.
      const landedCount = after.length - before.length;
      trace("host", landedCount > 0 ? "scratch slide landed but could not be named" : "scratch slide did not land", {
        before: before.length,
        after: after.length,
        fresh: fresh.length,
        // Named, because the whole defect was that this number existed and
        // nothing carried it out of here.
        landed: landedCount,
      });
      for (let i = 0; i < landedCount; i++) onLeftBehindUnnamed?.();
      return null;
    }
    // NO settle here, and the reason is measured rather than argued.
    //
    // office-js#2903's workaround is to wait a couple of seconds after adding a
    // slide before touching it, and on 2026-08-07 this function did exactly
    // that. The next real-host round answered **1 of 25** questions, against 19
    // of 26 on the build before it: `addScratchSlide` returned null every time,
    // so every question came back `no-scratch-slide` and the only row with an
    // answer was the cleanup's own.
    //
    // So this host is not the host that issue describes. Its freshly-added
    // slide does not need time — it resolves once and is refused ever after
    // (the behaviour `deleteSlideById` and `SlideThunk` are already built
    // around), and spending two seconds first only moves the one resolution
    // later, by which point the id is gone. Waiting made it strictly worse.
    //
    // Left as a comment rather than a switched-off constant: a knob nobody
    // should turn is worse than a paragraph saying why.
    // Prove the id is worth handing out. Every caller's next move is to resolve
    // it in a context of its own, so do that once here, where the answer is
    // still cheap and a `null` is survivable.
    const usable = await ppRun(async (context) => {
      const slide = context.presentation.slides.getItemOrNullObject(id);
      queueNullCheck(slide);
      await context.sync();
      return isLive(slide);
    });
    if (!usable) {
      trace("host", "scratch slide landed but its id will not resolve", { id });
      // Take it back out. It landed — the diff named it — so refusing to hand
      // out the id without also removing the slide would leave a blank one in
      // the deck on every attempt, which is the litter this whole function is
      // careful about everywhere else. `deleteSlideById` has a path that does
      // not need the id to resolve, which is exactly the case here.
      if (!(await deleteSlideById(id))) {
        trace("host", "could not remove the unusable scratch slide", { id });
        // Still in the deck, still this run's. Told to the caller here and only
        // here: a slide that was successfully taken back out is not left
        // behind, and counting it would make the clean-up owe a delete for a
        // slide already gone.
        onAdded?.(id);
      }
      return null;
    }
    return id;
  } catch {
    return null;
  }
}

/**
 * Every slide id in the deck, or undefined when the host would not say.
 *
 * Undefined rather than an empty array: "the deck has no slides" and "the deck
 * would not answer" are different facts, and `addScratchSlide` diffs two of
 * these — an unanswered read silently read as "empty" would make every existing
 * slide look brand new.
 */
export async function slideIds(): Promise<string[] | undefined> {
  return ppRun(async (context) => {
    const slides = context.presentation.slides;
    slides.load("items/id");
    await boundedSync(context, "listing the deck's slides", READBACK_TIMEOUT_MS);
    const items = loadedItems(slides);
    if (!items) return undefined;
    const ids = items.map((s) => loadedValue(() => s.id));
    return ids.every((id): id is string => typeof id === "string" && !!id) ? ids : undefined;
  });
}

/** The `run` token a slot tag's value carries, or "" when the value is not the JSON the harness writes. */
function slotRun(value: unknown): string {
  if (typeof value !== "string") return "";
  try {
    const run = (JSON.parse(value) as { run?: unknown } | null)?.run;
    return typeof run === "string" ? run : "";
  } catch {
    return "";
  }
}

/**
 * Of these slide ids, the ones that carry the harness's own `DEMO_SLOT_TAG` right now, or undefined when the host
 * would not say (no Slide.tags, a listing or tag read that failed).
 *
 * WHAT "CLEAN UP THE LAST ROUND" MAY DELETE. The round's slides are the ids that appeared between two listings, and a
 * co-author who adds a slide while the round runs appears in that diff too: a delete by the diff alone removes
 * their work. Every slide a round leaves behind on purpose (the demo deck, the results pages, a generated .pptx)
 * was stamped with the slot tag as it was made, and a slide a person added has none, so the tag is what says
 * "ours". A slide whose tag read did not answer is not claimed: unknown is not ours.
 *
 * WHOSE ROUND. The tag's `run` field is the token of the run that made the slide, and a slide pasted in from an
 * EARLIER round mid-round carries the old token and the same tag: claimed by "has the tag" alone, "Clean up the last
 * round" deleted a slide the person had put there. With `runs` (the ids this round minted, `runIdsSince`) a slide is
 * claimed only when its tag names one of them; a tag with no readable `run` is not claimed. Without `runs` a slide
 * is claimed for carrying the tag at all, which is all a caller with no round to compare against can say.
 */
export async function slotTaggedSlideIds(ids: string[], runs?: ReadonlySet<string>): Promise<string[] | undefined> {
  if (!ids.length) return [];
  if (!supports("1.3")) return undefined;
  try {
    return await ppRun(async (context) => {
      const slides = context.presentation.slides;
      slides.load("items/id");
      await boundedSync(context, "listing the deck's slides", READBACK_TIMEOUT_MS);
      const items = loadedItems(slides);
      if (!items) return undefined;
      const wanted = new Set(ids);
      const asked: { id: string; tag: { isNullObject: boolean } }[] = [];
      for (const slide of items) {
        const id = loadedValue(() => slide.id);
        if (typeof id !== "string" || !wanted.has(id)) continue;
        const tags = (
          slide as unknown as {
            tags: { getItemOrNullObject(k: string): { isNullObject: boolean; load(p?: string): void } };
          }
        ).tags;
        const tag = tags.getItemOrNullObject(DEMO_SLOT_TAG);
        tag.load("value");
        asked.push({ id, tag });
      }
      await boundedSync(context, "reading the slides' slot tags", READBACK_TIMEOUT_MS);
      return asked
        .filter((a) => loadedValue(() => a.tag.isNullObject) === false)
        .filter((a) => !runs || runs.has(slotRun(loadedValue(() => (a.tag as unknown as { value?: unknown }).value))))
        .map((a) => a.id);
    });
  } catch {
    return undefined;
  }
}

/**
 * After a draw fails, ask the deck what it still holds — the one measurement
 * that separates the two candidate causes of the own-slide crash.
 *
 * ROUND 370 LEFT A FORK NOTHING COULD SETTLE. On the 4:3 deck the add reports
 * `landed=1`, the listing puts the new slide at index 7 of 8, `getItemAt(7)`
 * throws `GeneralException`, and the next scenario opens on a deck of SEVEN.
 * Two readings fit that equally well:
 *
 *   the slide is GONE          — `slides.add()` acknowledged and absent under
 *                                load, which this archive has receipts for
 *   the slide is THERE and the host will not hand it over yet
 *
 * They need completely different fixes — one is a lost write, the other a
 * settle window — and nothing recorded so far can tell them apart. Reading the
 * deck length at the moment of failure does:
 *
 *   still listed under the same id       there, named — the slide survived, so
 *                                        nothing may be drawn again (if the deck
 *                                        shrank ahead of it, the index is what
 *                                        went stale, not the slide)
 *   not listed, deckSlides <= index      the index is past the end: it is gone
 *   not listed, deckSlides >  index      still there, re-keyed under a new name
 *
 * WHY HERE AND NOT IN A PROBE. The probe sheet asks its questions early, on a
 * scratch slide, in a healthy session. This failure arrives 670 seconds in, on
 * a 4:3 deck, behind a 103-shape batch — conditions a probe does not reproduce
 * and may never sample. This runs in the real conditions or not at all.
 *
 * Costs nothing on the success path: it is only reached once the draw has
 * already thrown. A FRESH context, because the one that just failed is spent.
 * And it swallows its own errors — a diagnostic that replaces the error it was
 * called to explain is worse than no diagnostic.
 */
export async function askWhatTheDeckStillHolds(
  slideId: string | undefined,
  index: number,
): Promise<"gone" | "there" | "re-keyed" | "unreadable"> {
  try {
    const ids = await slideIds();
    // THE LISTING IS ASKED BEFORE THE INDEX. "Gone" is a claim about the SLIDE,
    // and `ownSlideVanished` acts on it by redrawing the whole chart on the
    // visible slide, on the premise that "whatever had landed went with it".
    // This used to test `index >= ids.length` first, which is the same fact as
    // "our slide is missing" only when nothing else left the deck: a slide is
    // appended last, so ANY earlier slide deleted mid-draw moves it down one
    // place, `getItemAt(index)` runs off the end, and the old order read that
    // as gone while the deck still listed the slide under the same id with
    // every batch that had committed. The retry then drew the chart a second
    // time. Round 370's vanish is unaffected: there the id is missing too.
    const listed = ids?.includes(slideId ?? "") ?? false;
    const verdict = !ids ? "unreadable" : listed ? "there" : index >= ids.length ? "gone" : "re-keyed";
    trace("insert", "the draw failed — asking the deck what it still holds", {
      slideId,
      index,
      deckSlides: ids?.length ?? "unreadable",
      indexInRange: ids ? index < ids.length : "unreadable",
      stillListedUnderTheSameId: ids ? listed : "unreadable",
      reading: {
        unreadable: "unreadable",
        gone: "gone — the index is past the end of the deck",
        there:
          ids && index >= ids.length
            ? "there, listed under the same id, but the deck shrank ahead of it and the index no longer reaches it"
            : "there, listed under the same id, and refused anyway",
        "re-keyed": "there, but re-keyed under a name we do not hold",
      }[verdict],
    });
    return verdict;
  } catch {
    /* A diagnostic must never replace the error it is diagnosing. */
    return "unreadable";
  }
}

/**
 * Delete one slide by id, best-effort. True when it is gone (or already was).
 *
 * Only ever cleanup, so it is an `unwinding` call: after a Stop it waits out the view settle and is then sent, not abandoned.
 */
export function deleteSlideById(slideId: string): Promise<boolean> {
  return unwinding(() => deleteSlideByIdNow(slideId));
}

async function deleteSlideByIdNow(slideId: string): Promise<boolean> {
  try {
    const deleted = await ppRun(async (context) => {
      const slide = context.presentation.slides.getItemOrNullObject(slideId);
      queueNullCheck(slide);
      await context.sync();
      // Not a verdict, only a failed handle: the host either says it is gone or
      // will not say, and neither is a reason to stop trying to clean up. The
      // deck's own slide list settles it below.
      if (!isLive(slide)) return false;
      slide.delete();
      await boundedSync(context, "deleting a slide", READBACK_TIMEOUT_MS);
      return true;
    });
    // Verify from a FRESH read, and answer from the deck rather than from the
    // fact that nothing threw.
    //
    // This used to `return true` straight after the delete's sync, which is not
    // a report — it is an assumption wearing one. A queued `delete()` the host
    // accepts and does not perform raises nothing, and this project has the
    // receipts for exactly that shape of failure: `slides.add()` silently
    // dropped under load, whole decks taken and never landed, tag writes
    // acknowledged and absent. The self-test's visibility scenario is the one
    // that made it visible: it borrows a slide and gives it back, and it could
    // not tell a returned slide from a leaked one.
    if (deleted && (await slideIsGonePatiently(slideId))) return true;
  } catch {
    /* fall through — a context that failed has not proved the slide is still there */
  }
  return deleteSlideByPosition(slideId);
}

/**
 * `slideIsGone`, asked again on the draw's own schedule before it says no: a deck listing right after a delete can still hold the slide
 * (trace h2: a slide's shapes were listed 0.3 s after a delete that had worked). The first read that says gone ends the wait; a Stop ends
 * it at once and says not-confirmed, which the callers word as "may still be there".
 */
async function slideIsGonePatiently(slideId: string): Promise<boolean> {
  for (const ms of settleTiming.pauses) {
    if (
      ms &&
      (await untilStopped(
        pauseMs(ms).then(() => false),
        true,
      ))
    )
      return false;
    if (await slideIsGone(slideId)) return true;
  }
  return false;
}

/**
 * Whether the slide is confirmed absent — never "probably".
 *
 * The deck's own list is asked first because it is the stronger question: it is
 * one read of one collection, and a real host went on listing an id it had
 * stopped resolving individually. The single-object read is the fallback rather
 * than the primary for exactly that reason, but it stays, because a host that
 * will not describe its whole deck may still answer about one slide — and
 * dropping it would trade one blind spot for another.
 *
 * Both roads end at false when nobody will answer. A caller told "done" stops
 * looking, and every caller of this is cleaning something up.
 */
async function slideIsGone(slideId: string): Promise<boolean> {
  const ids = await slideIds().catch(() => undefined);
  if (ids) return !ids.includes(slideId);
  try {
    return await ppRun(async (context) => {
      const slide = context.presentation.slides.getItemOrNullObject(slideId);
      queueNullCheck(slide);
      await context.sync();
      return loadedValue(() => slide.isNullObject) === true;
    });
  } catch {
    return false;
  }
}

/**
 * Delete `count` slides ending at the deck's end, by POSITION, highest first.
 *
 * The only clean-up that survives 2026-08-11's finding. Delete-by-id cannot
 * work on this host — `the deck still lists 0 of 62 of these ids`, so every
 * by-id delete reports "already gone" and removes nothing — and position needs
 * no id at all: `slides.add()` appends, so a run's own slides are the last N.
 *
 * WHICH slides is decided by `positionalSweepPlan`, away from any host call and
 * under test, because that decision is the safety and this function is only the
 * hands. It never chooses for itself.
 *
 * Highest index first, so removing one cannot shift the index of another still
 * to go. Each delete is queued into one batch and committed together: on a host
 * that stops answering mid-sweep this leaves the deck consistent, and the
 * caller's own before/after count is what says how much actually went.
 *
 * Returns how many the DECK lost, never how many deletes were issued. This file
 * has now twice shipped a clean-up that reported work it had not done, and both
 * times the deck was the thing that knew.
 */
export async function deleteTrailingSlides(from: number, count: number): Promise<number> {
  if (count <= 0 || from < 0) return 0;
  const before = (await slideIds().catch(() => undefined))?.length;
  try {
    await ppRun(async (context) => {
      for (let i = from + count - 1; i >= from; i--) {
        context.presentation.slides.getItemAt(i).delete();
      }
      await boundedSync(context, `deleting ${count} trailing slide(s)`, READBACK_TIMEOUT_MS);
    });
  } catch {
    /* fall through to the count — a throw does not say nothing was removed */
  }
  const after = (await slideIds().catch(() => undefined))?.length;
  if (before === undefined || after === undefined) return 0;
  return Math.max(0, before - after);
}

/**
 * Take out a slide the host will not hand back by id, by finding it in the
 * deck's own list and deleting it where it stands.
 *
 * Needed because `getItemOrNullObject` is not the last word on whether a slide
 * exists. A real PowerPoint on the web resolved a freshly-added slide's id once
 * and then refused it — while still listing that same id in
 * `slides.load("items/id")`. The slide was plainly there; only the lookup was
 * broken. `deleteSlideById` treated the refusal as "gone, nothing to do" and
 * reported success, so a host-probe run left fourteen blank slides in the deck
 * and said it had cleaned up after itself. `withSlideDeselected` has the same
 * cleanup on the same call, on the user's own deck.
 *
 * Positional deletes are how an add-in destroys someone's work, so the index is
 * re-read and matched against the id before anything is deleted. One extra
 * round trip is the price of never deleting the wrong slide.
 */
async function deleteSlideByPosition(slideId: string): Promise<boolean> {
  const ids = await slideIds().catch(() => undefined);
  if (!ids) return false;
  const index = ids.indexOf(slideId);
  // NOT in the deck's list, which this used to read as "already gone" — the one
  // reading that came from the deck rather than from a proxy that would not
  // answer. On this host that reading is false, and 2026-08-11 (`756682e`)
  // measured it rather than arguing it: of the 62 scratch slides a probe run
  // was deleting, `the deck still lists 0 of 62 of these ids`. Zero. Every one
  // of those deletes took this branch, returned true, and deleted nothing; the
  // deck went from 65 slides to 65 while the run reported a clean sweep.
  //
  // Both id lists come from the SAME `slideIds()` projection minutes apart —
  // the add captured its id from it, this reads it back — so "the id is not
  // there" cannot mean the slide is not there. It means the deck is answering
  // about the same slide under a different name.
  //
  // So: UNKNOWN, not gone. This makes the function claim less and delete no
  // more, which is the only safe direction on a call that removes slides from
  // someone's presentation. The caller's count check (`slidesActuallyReturned`)
  // is what turns the honest false into an honest report.
  if (index < 0) return false;
  try {
    await ppRun(async (context) => {
      const slide = context.presentation.slides.getItemAt(index);
      slide.load("id");
      await context.sync();
      if (loadedValue(() => slide.id) !== slideId) return;
      slide.delete();
      await boundedSync(context, "deleting a slide by position", READBACK_TIMEOUT_MS);
    });
  } catch {
    return false;
  }
  return slideIsGone(slideId);
}

export function getTargetSlide(context: PowerPoint.RequestContext, slideId?: string): PowerPoint.Slide {
  if (slideId) {
    // getItem, not getItemOrNullObject: this returns synchronously, before any
    // sync could tell us whether the id resolved, so there is no null to check.
    //
    // THIS CATCH ONLY EVER FIRES AGAINST THE TEST FAKE. Office.js `getItem`
    // hands back a proxy and a dead id is refused at the first sync that uses it
    // ("GeneralException at SlideCollection.getItem on the FIRST batch" is in the
    // crash records), long after this has returned. The comment here used to say
    // "a dead id throws here and the selected slide is the honest fallback",
    // which is a description of the fake. A caller that wants the selected slide
    // for a slide that is not there must establish that from the deck's listing
    // and pass NO id — `insertSceneIntoSlideInner` does. The catch stays because
    // a host that does throw here should still land on the selected slide.
    try {
      return context.presentation.slides.getItem(slideId);
    } catch {
      /* the slide is gone — fall through to whatever the user is looking at */
    }
  }
  try {
    return context.presentation.getSelectedSlides().getItemAt(0);
  } catch {
    return context.presentation.slides.getItemAt(0);
  }
}
