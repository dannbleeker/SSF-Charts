/**
 * Slides of the open deck: listing, counting, adding with retries, and deleting them.
 */
import { isLive, loadedItems, loadedValue, queueNullCheck } from "./office-proxy-read";
import { say } from "./said";
import { trace } from "../core/trace";
import { ppRun } from "./host-run";
import { boundedSync, isTimeout, withTimeoutOrVerify } from "./host-deadline";
import { COUNT_SETTLE_MS, READBACK_TIMEOUT_MS, readbackTimeoutMs } from "./host-timing";
import type { SlideThunk } from "./render-types";
import { DEMO_SLOT_TAG, isFurniturePlaceholder, isPlaceholderShape } from "./chart-tags";
import { errorText } from "./office-error-text";
import { supports } from "./host-support";
import { parseSlotTag } from "./slide-proof";
import { unwinding } from "./view-settle";
import { pauseMs, settleTiming } from "./draw-first";
import { untilStopped } from "./run-stop";

/**
 * How many slide masters the deck holds, or `undefined` if the host will not say. It decides whether inserting a generated .pptx
 * quietly adds that file's own master to the deck (see `mastersAfter` in `insertSlidesFromPptx`). Its own context, so a trace can call
 * it after another call has finished without being able to fail that call.
 */
export async function masterCount(): Promise<number | undefined> {
  try {
    return await ppRun(async (context) => {
      const masters = context.presentation.slideMasters;
      masters.load("items/id");
      await boundedSync(context, "counting the slide masters", READBACK_TIMEOUT_MS);
      return loadedItems(masters)?.length;
    });
  } catch {
    return undefined;
  }
}

/**
 * The blank layout to add a slide with, AND THE MASTER IT BELONGS TO: only ever from the DECK'S OWN master, the last slide's.
 * `undefined` is a real answer: the add is then made with nothing and the slide inherits.
 *
 * A slide added with no layout inherits the previous slide's (the title slide on a fresh deck, with its placeholders showing through),
 * and we draw every element ourselves. Matched on `type`, not on the name: the name is localised ("Tom" on a Danish master).
 *
 * The master is returned with the layout because a layout sent alone is an error unless it is on the master of the last slide
 * (`AddSlideOptions`: with no `slideMasterId` the default is the previous slide's master). Measured over 220 archived rounds, at 16:9:
 * a one-master deck crashed 9 of 182, a two-master deck 4 of 4 (27 of 30 at 4:3), so it is the master and not the aspect ratio. A
 * rejected add makes PowerPoint discard the revision and roll the deck back (`errorLocalChangeLostSingleUser`), which is why the slide
 * is listed twice and then gone, and why `getItemAt(index)` lands past the end.
 *
 * Sending the master does not make a foreign layout legal (measured on PowerPoint for the web). With master 0 (11 layouts, one Blank)
 * used by slide 1 and master 1 (one layout, no Blank) used by the last slide, master 0 + its own Blank was refused ("layoutId must
 * belong to the slide master used for the new slide"), as was that layout alone or with the last slide's master. Master 0 alone,
 * anything on master 1, and add() with nothing were accepted. So a Blank layout is taken from the deck's own master and from no other.
 * When that master has none the answer is `undefined`, and `addSlides` clears the empty placeholders the inherited layout brings
 * (`clearInheritedPlaceholders`). A deck with no slides has no last slide: its default is the first master.
 */
export async function blankLayoutTarget(
  context: PowerPoint.RequestContext,
): Promise<{ layoutId: string; slideMasterId: string } | undefined> {
  try {
    const masters = context.presentation.slideMasters;
    masters.load("items/id,items/layouts/items/id,items/layouts/items/type");
    await boundedSync(context, "reading the deck's layouts", READBACK_TIMEOUT_MS);
    const deck = await deckMasterOf(context);
    // Compared on the part before the `#`: one master answers to two names. Measured: walked out of `slideMasters` it read
    // `2147483660#2460954070`, and through `Slide.slideMaster` `2147483660`.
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
      // `matchedTheDeck` is true by construction: the layout is only ever the deck's own master's.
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
    await boundedSync(context, "reading the deck's last slide", READBACK_TIMEOUT_MS);
    const items = loadedItems(slides);
    if (!items) return { id: undefined, empty: false };
    // The loaded item, not a fresh `getItemAt`: a by-index handle on this host does not reliably carry `slideMaster`.
    const last = items[items.length - 1];
    if (!last) return { id: undefined, empty: true };
    last.slideMaster.load("id");
    await boundedSync(context, "reading the deck's last slide", READBACK_TIMEOUT_MS);
    return { id: loadedValue(() => last.slideMaster.id), empty: false };
  } catch {
    return { id: undefined, empty: false };
  }
}

/**
 * What each slide's shape count is right now, in a context of its own: a `getCount()` queued in the same sync as the adds returns the
 * count from BEFORE them. Best-effort: a slide whose count cannot be taken is absent from the map, and nothing here may cost an update.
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
 * The host's own count of what each slide holds, exported for the scenario that needs it, not for the renderer: a `getCount()` inside
 * `updateChartsInSlides` would add a sync to the path being timed. Groups count as ONE shape to the host, so this under-represents
 * what a slide holds.
 */
export async function slideOccupancy(slideIds: string[]): Promise<Map<string, number>> {
  return (await slideShapeCounts(slideIds)).counts;
}

/**
 * The shape count of each slide, and the ids whose count would not settle. A read of this host is not a measurement: `getCount()` can
 * lag a commit this code already awaited (measured: four slides read 24 shapes while holding one group, the host having caught up with
 * the draw batches but not the `addGroup`), and one read in that window invents a chart-sized leak.
 *
 * With `settle`, a second read is taken a settle-delay after the first and kept; where the two disagree the id is marked unsettled
 * rather than dropped (measured: of 76 such slides the deck's final count matched the second read 48 times and the first never), so
 * the pool decides what the reading is worth. Without `settle` there is one read: nothing has just been committed for the host to be
 * behind on.
 */
export async function slideShapeCounts(
  slideIds: string[],
  settle = false,
): Promise<{ counts: Map<string, number>; unsettled: Set<string> }> {
  const ids = [...new Set(slideIds)].filter(Boolean);
  if (!ids.length) return { counts: new Map(), unsettled: new Set() };
  // Only the after-reading follows an addGroup, so only it pays the delay.
  if (!settle) return { counts: await countSlideShapesOnce(ids), unsettled: new Set() };
  const first = await countSlideShapesOnce(ids);
  await new Promise((r) => setTimeout(r, COUNT_SETTLE_MS));
  const second = await countSlideShapesOnce(ids);
  const counts = new Map<string, number>();
  const unsettled = new Set<string>();
  for (const [id, n] of second) {
    // The second read either way, flagged when the two disagree so the reader can weigh it.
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
 * How many `slides.add()` calls `addSlides` confirmed missing from a settled, fresh-context readback even after every retry round.
 * Not `DemoReport.addsIssued - slidesAdded`, which measures the deck-growth shortfall of a whole run and can be cancelled out elsewhere.
 * Reset by `insertDemoDeck` at the start of every run; surfaced via `DemoReport.addsLostAtCommit`.
 */
export let lastAddsLost = 0;

/** Forget the previous run's confirmed losses; see above. */
export function resetAddsLost(): void {
  lastAddsLost = 0;
}

/**
 * How many retry rounds `addSlides` gets after the initial add. A retry is issued under the same load that caused the drop, so one is
 * not reliably enough (measured: Presentation_3.pptx lost 10 of 20 adds in one burst). Rounds 2 and 3 run only on a deck that is
 * already short. The bound stays small because three drops under separate contexts mean the host is refusing, not dropping.
 */
export const MAX_ADD_RETRY_ROUNDS = 3;

/**
 * Append `count` blank slides and return a fresh-proxy thunk for each, by index off a `getCount()` taken in its own sync BEFORE the
 * adds (`slides.add()` appends, so the new slides are `start .. start+count-1`).
 *
 * The count this context sees right after the commit sync is not trusted: a `getCount()` queued in the same sync as the adds returns
 * the PRE-add total on PowerPoint web. A FRESH context counts instead and is compared against `start + count`, because the web host
 * silently drops some `slides.add()` calls under load (measured: 10 slides for 20 adds in Presentation_3.pptx).
 *
 * A deficit gets up to `MAX_ADD_RETRY_ROUNDS` rounds of issuing the missing adds in a fresh context and re-verifying from another; each
 * round re-reads the deficit. If it outlives every round the shortfall is added to `lastAddsLost`, warned, and thunks are returned for
 * only the slides that landed (fewer than `count`).
 *
 * Not via `slides.items` (a snapshot, stale in the adds' sync) and not by loading ids to re-acquire `getItem(id)` (the web host
 * mis-round-trips that id).
 */
export async function addSlides(
  context: PowerPoint.RequestContext,
  count: number,
  layout: { layoutId: string; slideMasterId: string } | undefined,
  progress?: { committed: boolean; issued?: number },
): Promise<SlideThunk[]> {
  if (count <= 0) return [];
  const slides = context.presentation.slides;
  const before = slides.getCount();
  await boundedSync(context, "adding slides", READBACK_TIMEOUT_MS);
  const start = before.value;
  // The options the adds are made with: dropped for good once the host has refused them (see `addWithoutOptions`).
  let options = layout;
  try {
    for (let i = 0; i < count; i++) slides.add(options ? { ...options } : undefined);
    await boundedSync(context, "adding slides", READBACK_TIMEOUT_MS);
  } catch (err) {
    // An add nobody answered may land yet: not a refusal, and the caller must not say no slide was added.
    if (progress && isTimeout(err)) progress.committed = true;
    if (!refusedItsOptions(err)) throw err;
    options = undefined;
    await addWithoutOptions(count, start, err, !!layout, progress);
  }
  // A caller whose later step threw can tell "the adds were refused" from "they landed".
  if (progress) progress.committed = true;
  // How many adds the host answered, which is not how many slides can be handed out: a retry of an add that was only counted late lands twice.
  if (progress) progress.issued = count;

  let landed = await slideCount();
  let have = landed - start;
  let deficit = count - have;
  // Every add is traced, not only the failures: a record that speaks only on failure cannot say which part of a run made a slide.
  trace("host", "slides added", { requested: count, landed: have, from: start });
  for (let round = 0; deficit > 0 && round < MAX_ADD_RETRY_ROUNDS; round++) {
    const toAdd = deficit;
    await ppRun(async (retryContext) => {
      const retrySlides = retryContext.presentation.slides;
      for (let i = 0; i < toAdd; i++) retrySlides.add(options ? { ...options } : undefined);
      await boundedSync(retryContext, "adding slides", READBACK_TIMEOUT_MS);
    });
    if (progress) progress.issued = (progress.issued ?? count) + toAdd;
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
  // Confirm the deck is that long FROM THIS CONTEXT before handing out indices into it: `landed` comes from `slideCount()`'s own
  // context, and where the two disagree `getItemAt(i)` for an unaddressable `i` answered a bare GeneralException from inside the draw.
  const seen = context.presentation.slides.getCount();
  await boundedSync(context, "adding slides", READBACK_TIMEOUT_MS);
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
 * The adds a host refused for their options, made again with NOTHING: the slide then inherits the last slide's layout on its master,
 * which the host took on every deck measured (see `blankLayoutTarget`).
 *
 * A refused batch may have added some slides, so what is added is what is MISSING, read in a context of its own. If the add with
 * nothing is refused as well, or the deck cannot be counted, the error is in words, not the host's text (that is in the trace).
 */
async function addWithoutOptions(
  count: number,
  start: number,
  refused: unknown,
  hadOptions: boolean,
  progress: { committed: boolean } | undefined,
): Promise<void> {
  const said = say(
    "PowerPoint refused to add a slide to this deck. Check the deck for slides that were added, then try again.",
  );
  trace("host", "slides.add was refused for its options", { hadOptions, error: errorText(refused) });
  if (!hadOptions) throw new Error(said);
  try {
    const landed = Math.max(0, (await slideCount()) - start);
    const missing = count - landed;
    trace("host", "adding again with no layout: the refused batch left some slides", { landed, missing });
    if (missing <= 0) return;
    await ppRun(async (retryContext) => {
      for (let i = 0; i < missing; i++) retryContext.presentation.slides.add();
      await boundedSync(retryContext, "adding slides", READBACK_TIMEOUT_MS);
    });
  } catch (err) {
    if (progress && isTimeout(err)) progress.committed = true;
    trace("host", "the add with no layout failed too", { error: errorText(err) });
    throw Object.assign(new Error(said), { cause: err });
  }
}

/**
 * Remove the EMPTY placeholders an inherited layout brought onto the slides an add with no layout just made: they would show under what
 * is drawn over them. Never the date, footer and slide-number placeholders (addressing the date one on the web rejects the whole sync,
 * `isFurniturePlaceholder`), and never one that holds text: the slides are named by position, so a slide a co-author added between the
 * count and the add may be what a position names, and its typed title is theirs. Called only when the add made exactly the slides
 * asked for. The text is read before anything is deleted (one more round trip, only when a slide shows a placeholder to clear). Best
 * effort, in a context of its own: a host that refuses leaves the placeholders.
 */
async function clearInheritedPlaceholders(start: number, n: number): Promise<void> {
  try {
    const removed = await ppRun(async (c) => {
      const lists = Array.from({ length: n }, (_, i) => c.presentation.slides.getItemAt(start + i).shapes);
      for (const shapes of lists) shapes.load("items/type,items/name");
      await boundedSync(c, "reading the new slides' placeholders", READBACK_TIMEOUT_MS);
      const empty: PowerPoint.Shape[] = [];
      for (const shapes of lists)
        for (const shape of loadedItems(shapes) ?? [])
          if (isPlaceholderShape(shape) && !isFurniturePlaceholder(shape)) empty.push(shape);
      if (!empty.length) return 0;
      for (const shape of empty) shape.textFrame.textRange.load("length");
      await boundedSync(c, "reading the new slides' placeholders", READBACK_TIMEOUT_MS);
      // Only a length read back as exactly 0 clears a placeholder: text, or a host that would not say, keeps it.
      const clear = empty.filter((shape) => loadedValue(() => shape.textFrame.textRange.length) === 0);
      for (const shape of clear) shape.delete();
      if (clear.length) await boundedSync(c, "clearing the new slides' placeholders", READBACK_TIMEOUT_MS);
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
    // No safe default, deliberately: callers measure a delta with this, and a fabricated 0 would read as "the deck is empty".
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
 * `slideCount()`, re-read once after a settle when it comes back SHORT: this host reports slides late (measured: a count of 5 for a
 * deck of 7, with nothing refused), and a caller sizing a range from that count would examine half the slides. Only a short first
 * read pays the wait. Returns whatever the second read says; what a persistent shortfall MEANS is the caller's.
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
 * The scratch slide's id as the deck lists it NOW, without adding anything. The id `addScratchSlide` hands back stops resolving
 * later (measured: 61 of 64 scratch replacements began with `getItemOrNullObject(<held id>)` answering null, the held id being in a
 * different id space from the listing's, e.g. `4123571114#123571113` against `256#2587447327`). `slides.add()` appends and the
 * probe is the only thing in a round that adds slides, so the last slide IS the scratch slide.
 *
 * Returns undefined when the deck will not list or holds nothing the run could have added: a deck of one slide has no scratch slide,
 * and claiming the user's own is the one mistake worth more than every add this saves.
 */
export async function scratchSlideIdByPosition(deckAtStart: number): Promise<string | undefined> {
  const ids = await slideIds();
  if (!ids || ids.length <= Math.max(0, deckAtStart)) return undefined;
  return ids[ids.length - 1];
}

/**
 * Append a blank slide and return its id, or null if it did not land. Verified like `addSlides`: a count queued in the add's own sync
 * reports the PRE-add total on PowerPoint web and the web host drops `slides.add()` under load, so a scratch slide that did not land
 * reports null rather than an id nobody can select or delete.
 *
 * The id is found by DIFFING the deck's ids before and after, then proved by resolving it once more (measured: the web host resolved
 * the same id once and then never again, so reading an id is not having a handle). Position alone is not trusted, since a host that
 * appends anywhere but the end would hand back one of the user's slides to be deleted. But this host renumbers an existing slide when
 * it appends one, so ONE new slide can read as several new ids and the diff cannot choose. The fallback then claims the LAST slide,
 * only when the deck grew by exactly one and that id was not in the deck a moment ago (`test/host-probe.test.ts` arms
 * `renumbersOnAdd` and `addsAtFront` together to prove it).
 *
 * `budgetMs` bounds the add for callers who cannot afford the default `READBACK_TIMEOUT_MS` (ninety seconds, sized for a twenty-slide
 * repair page). Measured: successful adds took 0.21s to 4.0s and failures the full ninety.
 */
export async function addScratchSlide(
  budgetMs?: number,
  /**
   * Called for a slide this run added, could not use, and could not take back out: one it has LEFT BEHIND. The clean-up sweep clamps
   * at "no more than this run added", so it must hear of every slide the run put in the deck. Not the return value, which means
   * "an id you may use".
   */
  onAdded?: (id: string) => void,
  /** Called for a slide that LANDED and could not be named: there is no id to give, but the sweep clamp needs the COUNT. */
  onLeftBehindUnnamed?: () => void,
): Promise<string | null> {
  try {
    const before = await slideIds();
    // Bounded, and then ASKED: a raw `await context.sync()` hangs forever on a host that never resolves the promise though the slide
    // gets added (office-js#1650), and the before/after id diff below names the slide anyway.
    await withTimeoutOrVerify(
      ppRun(async (context) => {
        const layout = await blankLayoutTarget(context);
        context.presentation.slides.add(layout ? { ...layout } : undefined);
        try {
          await boundedSync(context, "adding a test slide", READBACK_TIMEOUT_MS);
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
    // A host that will not list its slides cannot be diffed, and a slide nobody can name is litter.
    if (!before || !after) {
      trace("host", "scratch slide: the deck would not list its slides", { before: !!before, after: !!after });
      return null;
    }
    const known = new Set(before);
    const fresh = after.filter((id) => !known.has(id));
    // Exactly one new id, or the position rule below. This host RENUMBERS an existing slide when it appends one, so one add can
    // read as two or three new ids. Measured over 119 events in 63 archived rounds: two new ids 97 times (deck before: median 12
    // slides) and three 22 times (median 77), so about one append in five, more on a big deck.
    // The fallback claims by position and only where the evidence covers it: `slides.add()` appends, so the slide we added is last.
    // The deck must have grown by exactly one and the last id must be new, so a slide that was already in the deck is never claimed.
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
      // Grew but unnameable is not "did not land", and the difference is a leak: either the add failed, or it worked and this host
      // will not say which slide it was. In the second case the deck holds a slide the run has no record of, and the clean-up sweep
      // clamps at "no more than this run added". So how many landed is carried out (measured: the deck grew by exactly two in all
      // ten events of this branch in nine rounds, never one).
      const landedCount = after.length - before.length;
      trace("host", landedCount > 0 ? "scratch slide landed but could not be named" : "scratch slide did not land", {
        before: before.length,
        after: after.length,
        fresh: fresh.length,
        landed: landedCount,
      });
      for (let i = 0; i < landedCount; i++) onLeftBehindUnnamed?.();
      return null;
    }
    // No settle here (measured): office-js#2903's workaround of waiting a couple of seconds after adding a slide made the next
    // real-host round answer 1 of 25 questions (19 of 26 on the build before), because the fresh slide resolves once and is refused
    // ever after, so a wait only moves that one resolution later, past the point the id is gone.
    // Prove the id is worth handing out: every caller resolves it in a context of its own next, so do that once here, where a `null`
    // is survivable.
    const usable = await ppRun(async (context) => {
      const slide = context.presentation.slides.getItemOrNullObject(id);
      queueNullCheck(slide);
      await boundedSync(context, "adding a test slide", READBACK_TIMEOUT_MS);
      return isLive(slide);
    });
    if (!usable) {
      trace("host", "scratch slide landed but its id will not resolve", { id });
      // Take it back out: it landed, so refusing the id without removing the slide would leave a blank one per attempt.
      // `deleteSlideById` has a path that does not need the id to resolve.
      if (!(await deleteSlideById(id))) {
        trace("host", "could not remove the unusable scratch slide", { id });
        // Still in the deck and still this run's. Told to the caller only here: a slide taken back out would make the clean-up owe
        // a delete for a slide already gone.
        onAdded?.(id);
      }
      return null;
    }
    return id;
  } catch {
    return null;
  }
}

/** The ids of a loaded slide collection, or undefined where one of them cannot be read. */
export function idsOf(slides: PowerPoint.SlideCollection): string[] | undefined {
  const ids = loadedItems(slides)?.map((s) => loadedValue(() => s.id));
  return ids?.every((id): id is string => typeof id === "string" && !!id) ? ids : undefined;
}

/**
 * Every slide id in the deck, or undefined when the host would not say: undefined and an empty list differ, and `addScratchSlide`
 * diffs two reads, so an unanswered read taken as "empty" would make every existing slide look new.
 */
export async function slideIds(): Promise<string[] | undefined> {
  return ppRun(async (context) => {
    const slides = context.presentation.slides;
    slides.load("items/id");
    await boundedSync(context, "listing the deck's slides", READBACK_TIMEOUT_MS);
    return idsOf(slides);
  });
}

/** The `run` token a slot tag's value carries, or "" when the value is not the JSON the harness writes. */
function slotRun(value: unknown): string {
  return (typeof value === "string" && parseSlotTag(value)?.run) || "";
}

/**
 * Of these slide ids, the ones that carry the harness's own `DEMO_SLOT_TAG` right now, or undefined when the host would not say (no
 * Slide.tags, a failed listing or tag read).
 *
 * What "clean up the last round" may delete: the round's slides are the ids that appeared between two listings, and a co-author's
 * slide added meanwhile is in that diff too. Every slide a round leaves on purpose was stamped with the slot tag and a person's has
 * none, so the tag says "ours"; a slide whose tag read did not answer is not claimed. The tag's `run` field is the token of the run that
 * made the slide, so with `runs` (the ids this round minted, `runIdsSince`) a slide pasted in from an earlier round, which carries the
 * old token, is not claimed, nor is a tag with no readable `run`. Without `runs` the tag alone claims.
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
 * After a draw fails, ask the deck what it still holds, to tell a slide that is GONE (a lost write) from one that is THERE and that
 * the host will not hand over yet: they need different fixes. Read in a FRESH context (the failed one is spent), and it swallows its
 * own errors, since a diagnostic must not replace the error it explains.
 *
 *   still listed under the same id       there: nothing may be drawn again (if the deck shrank ahead of it, the index went stale)
 *   not listed, deckSlides <= index      gone: the index is past the end
 *   not listed, deckSlides >  index      re-keyed under a new name
 */
export async function askWhatTheDeckStillHolds(
  slideId: string | undefined,
  index: number,
): Promise<"gone" | "there" | "re-keyed" | "unreadable"> {
  try {
    const ids = await slideIds();
    // The listing is asked BEFORE the index: `ownSlideVanished` acts on "gone" by redrawing the chart on the visible slide. A slide is
    // appended last, so any earlier slide deleted mid-draw moves it down and `getItemAt(index)` runs off the end while the deck still
    // lists it under the same id; testing the index first read that as gone and drew the chart twice.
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
 * Delete one slide by id, best-effort. True when the deck confirms it is gone; false for all else, an id the deck does not list included.
 *
 * Only ever cleanup, so it is an `unwinding` call: after a Stop it waits out the view settle and is then sent, not abandoned.
 */
export function deleteSlideById(slideId: string): Promise<boolean> {
  return unwinding(() => deleteSlideByIdNow(slideId));
}

async function deleteSlideByIdNow(slideId: string): Promise<boolean> {
  let sent = false;
  try {
    const deleted = await ppRun(async (context) => {
      const slide = context.presentation.slides.getItemOrNullObject(slideId);
      queueNullCheck(slide);
      await boundedSync(context, "looking a slide up", READBACK_TIMEOUT_MS);
      // Only a failed handle, not a verdict: the deck's own slide list settles it below.
      if (!isLive(slide)) return false;
      slide.delete();
      sent = true;
      await boundedSync(context, "deleting a slide", READBACK_TIMEOUT_MS);
      return true;
    });
    // Verify from a FRESH read and answer from the deck, not from the fact that nothing threw: a queued `delete()` the host accepts and
    // does not perform raises nothing (as with `slides.add()` dropped under load and tag writes acknowledged and absent).
    if (deleted && (await slideIsGonePatiently(slideId))) return true;
  } catch {
    // No answer is not "still there": a delete the host was sent, for an id it had just resolved, may have landed. The deck is asked.
    if (sent && (await slideIsGonePatiently(slideId))) return true;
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
 * Whether the slide is confirmed absent, never "probably". The deck's own list is asked first: a real host went on listing an id it had
 * stopped resolving individually. The single-object read is the fallback, for a host that will not describe its whole deck but may
 * answer about one slide. Both end at false when nobody answers, since a caller told "done" stops looking.
 */
async function slideIsGone(slideId: string): Promise<boolean> {
  const ids = await slideIds().catch(() => undefined);
  if (ids) return !ids.includes(slideId);
  try {
    return await ppRun(async (context) => {
      const slide = context.presentation.slides.getItemOrNullObject(slideId);
      queueNullCheck(slide);
      await boundedSync(context, "looking for a deleted slide", READBACK_TIMEOUT_MS);
      return loadedValue(() => slide.isNullObject) === true;
    });
  } catch {
    return false;
  }
}

/**
 * Delete `count` slides ending at the deck's end, by POSITION, highest first so removing one cannot shift the index of another. By id
 * cannot work on this host (measured: `the deck still lists 0 of 62 of these ids`, so every by-id delete reported "already gone" and
 * removed nothing), and `slides.add()` appends, so a run's own slides are the last N. WHICH slides is decided by `positionalSweepPlan`,
 * away from any host call and under test; this function only carries it out. The deletes are one batch: on a host that stops
 * answering mid-sweep the caller's own before/after count says how much went.
 *
 * Returns how many the DECK lost, never how many deletes were issued.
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
 * Take out a slide the host will not hand back by id, by finding it in the deck's own list and deleting it where it stands.
 * `getItemOrNullObject` is not the last word on whether a slide exists: a real web host resolved a fresh slide's id once, then refused it
 * while still listing it in `slides.load("items/id")`. Positional deletes are how an add-in destroys someone's work, so the index is
 * re-read and matched against the id before anything is deleted.
 */
async function deleteSlideByPosition(slideId: string): Promise<boolean> {
  const ids = await slideIds().catch(() => undefined);
  if (!ids) return false;
  const index = ids.indexOf(slideId);
  // Not in the deck's list is UNKNOWN, not gone: measured, `the deck still lists 0 of 62 of these ids` for slides that were there, so
  // reading it as "already gone" returned true and deleted nothing. This claims less and deletes no more; the caller's count check
  // (`slidesActuallyReturned`) turns the honest false into a report.
  if (index < 0) return false;
  let sent = false;
  try {
    await ppRun(async (context) => {
      const slide = context.presentation.slides.getItemAt(index);
      slide.load("id");
      await boundedSync(context, "checking a slide before it is deleted", READBACK_TIMEOUT_MS);
      if (loadedValue(() => slide.id) !== slideId) return;
      slide.delete();
      sent = true;
      await boundedSync(context, "deleting a slide by position", READBACK_TIMEOUT_MS);
    });
  } catch {
    if (!sent) return false;
  }
  return slideIsGonePatiently(slideId);
}

export function getTargetSlide(context: PowerPoint.RequestContext, slideId?: string): PowerPoint.Slide {
  if (slideId) {
    // `getItem`, not `getItemOrNullObject`: this returns synchronously, before any sync could say whether the id resolved. The catch
    // only fires against the test fake: Office.js hands back a proxy and a dead id is refused at the first sync that uses it, long after
    // this returns. A caller wanting the selected slide for a slide that is gone must establish that from the deck's listing and pass NO
    // id (`insertSceneIntoSlideInner` does). The catch stays for a host that does throw here.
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
