/**
 * Reconciling the deck after a batch of slides was added: find the blanks, tag, delete the strays.
 */
import {
  type ExpectedItem,
  keptTwins,
  NOT_COMPLETE_NAME,
  planReconcile,
  type ReconcileOptions,
  type ReconcilePlan,
  refusedClaims,
  type SlideSnapshot,
} from "../core/reconcile";
import { trace } from "../core/trace";
import { loadedItems, loadedValue, untrack } from "./office-proxy-read";
import { errorText } from "./office-error-text";
import { boundedRun } from "./host-deadline";
import { ppRun } from "./host-run";
import { CHART_TAG, DEMO_SLOT_TAG, GROUP_NAME, isPlaceholderShape } from "./chart-tags";
import { COUNT_SETTLE_MS, READBACK_PAGE } from "./host-timing";
import { isStopRequested } from "./run-stop";
import { slotTagsLookUnpublished, supports } from "./host-support";
import { rescueGroupAndTag, retagSlideChart } from "./settle";
import { parseSlotTag, proveSlide, type SlideProof } from "./slide-proof";
import { pushAll } from "../core/agg";

/** Top-level shape counts for slides [start, end), read in one settled sync. */
async function shapeCounts(start: number, end: number): Promise<number[]> {
  return boundedRun(`counting shapes on slides ${start}-${end - 1}`, async (context) => {
    const counts: { value: number }[] = [];
    for (let i = start; i < end; i++) counts.push(context.presentation.slides.getItemAt(i).shapes.getCount());
    await context.sync();
    return counts.map((c) => c.value);
  });
}

/**
 * Backoff before the blank re-read. A struggling host reports transient zeros
 * for hundreds of ms after a shape commit — the first pass may see 0, the
 * settled slide has content. The 200ms wall-clock is under the observed 3%
 * false-blank rate on the real deck; tuneable so tests can pass 0 and skip it.
 */
let BLANK_REREAD_DELAY_MS = 200;

/** Test-only: change the backoff between the blank readback and its re-read. */
export function _setBlankReReadDelayForTest(ms: number): void {
  BLANK_REREAD_DELAY_MS = ms;
}

/**
 * Fetch the slot tag value from a slide by position, in a settled sync. Absent
 * when the host lacks Slide.tags (pre-1.3) or the tag write itself was lost.
 */
async function readSlotTag(index: number): Promise<string | null> {
  return ppRun(async (context) => {
    const slide = context.presentation.slides.getItemAt(index) as unknown as {
      tags: { getItemOrNullObject(k: string): { isNullObject: boolean; value: string; load(): void } };
    };
    try {
      const tag = slide.tags.getItemOrNullObject(DEMO_SLOT_TAG);
      tag.load();
      await context.sync();
      if (tag.isNullObject) return null;
      return tag.value;
    } catch {
      return null;
    }
  });
}

/**
 * Find the ADDED slides (indices [before, after)) the host kept but left EMPTY,
 * returned as 1-based deck positions. Paged to stay clear of the web load ceiling.
 * A struggling host can report a transient 0 for a slide whose shapes have not
 * yet reconciled — a settled re-read after `BLANK_REREAD_DELAY_MS` catches this.
 * `complete` is false if any page's read faulted — so callers don't read an
 * empty list as "no blanks" when it really means "not fully measured".
 *
 * Enriched: each confirmed blank's slot tag is read back, so a caller can name
 * the missing chart by title rather than only its deck position.
 */
export async function findBlankAddedSlides(
  before: number,
  after: number,
): Promise<{ positions: number[]; items: { position: number; title: string | null }[]; complete: boolean }> {
  const candidates: number[] = [];
  let complete = true;
  for (let start = before; start < after; start += READBACK_PAGE) {
    const end = Math.min(start + READBACK_PAGE, after);
    try {
      const counts = await shapeCounts(start, end);
      counts.forEach((n, k) => {
        if (n === 0) candidates.push(start + k);
      });
    } catch {
      complete = false; // a page we could not read — do not claim it as clean
    }
  }
  if (candidates.length && BLANK_REREAD_DELAY_MS > 0) {
    // Let the host reconcile before re-reading — see BLANK_REREAD_DELAY_MS.
    await new Promise((r) => setTimeout(r, BLANK_REREAD_DELAY_MS));
  }
  const positions: number[] = [];
  for (let start = 0; start < candidates.length; start += READBACK_PAGE) {
    const page = candidates.slice(start, start + READBACK_PAGE);
    try {
      const again = await ppRun(async (context) => {
        const cs = page.map((i) => context.presentation.slides.getItemAt(i).shapes.getCount());
        await context.sync();
        return cs.map((c) => c.value);
      });
      page.forEach((i, k) => {
        if (again[k] === 0) positions.push(i + 1);
      }); // 1-based deck position
    } catch {
      complete = false;
    }
  }
  positions.sort((a, b) => a - b);
  // Name each confirmed blank via its slot tag (best-effort; null if untagged).
  const items: { position: number; title: string | null }[] = [];
  for (const pos of positions) {
    const raw = await readSlotTag(pos - 1);
    let title: string | null = null;
    if (raw) {
      try {
        const parsed = JSON.parse(raw) as { title?: string | null };
        title = parsed.title ?? null;
      } catch {
        /* not our shape of tag — leave title null */
      }
    }
    items.push({ position: pos, title });
  }
  return { positions, items, complete };
}

/**
 * Read the added range back as `SlideSnapshot`s — the settled truth a repair
 * pass reasons over.
 *
 * Three passes, each independently fault-tolerant, because a single sync that
 * touches every shape's tags AND every group's children on a struggling host
 * is exactly the kind of call this whole module exists to survive:
 *
 *  A. names + slot tag per slide — gives the shape count, the banner, whether
 *     a group is present, and which item the slide belongs to.
 *  B. the config tag, queued for every shape on slides that have any. Same
 *     shape of sweep `listChartsInDeck` already does deck-wide.
 *  C. the group's child count, one context per grouped slide, since reaching
 *     `Shape.group` on a host below PowerPointApi 1.8 poisons its whole sync.
 *
 * A pass that faults leaves its field unset rather than guessing: an unread
 * group reports `grouped` with no `groupChildren`, which `planReconcile` reads
 * as "do not touch this slide".
 */
export async function snapshotAddedSlides(before: number, after: number): Promise<SlideSnapshot[]> {
  return (await readAddedSlides(before, after)).snapshots;
}

/**
 * The same read, plus how many slides it could NOT see.
 *
 * A page whose read throws is skipped, which is the safe thing to do — an
 * unseen slide is never deleted. But its slides then simply are not in the
 * result, and an item that lives on one comes back `lost`: indistinguishable,
 * in the run summary, from a slide the host really did drop. "Gantt: lost"
 * when Gantt rendered perfectly is exactly the report that makes someone run
 * the insert again. `DemoReport.blanksRead` already draws this distinction for
 * the blank check; this is the same honesty for the repair pass.
 */
export async function readAddedSlides(
  before: number,
  after: number,
  /**
   * Run passes B and C here, over everything pass A read.
   *
   * False lets a caller locate the span FIRST and enrich only that. Pass A has
   * to stay deck-wide — the span is discoverable only by reading slot tags, and
   * assuming this run's slides sit at the tail is a bug this project has already
   * shipped once (`insertSlidesFromBase64` put them at the FRONT on the first
   * real run). Passes B and C are the expensive ones and none of their answers
   * outside the span can ever be acted on: on a 39-slide deck holding earlier
   * work, that is a tag read and two group-count syncs per slide, spent on
   * charts the repair will never touch.
   */
  enrich = true,
): Promise<{ snapshots: SlideSnapshot[]; unread: number }> {
  const snapshots: SlideSnapshot[] = [];
  let unread = 0;
  for (let start = before; start < after; start += READBACK_PAGE) {
    const end = Math.min(start + READBACK_PAGE, after);
    // A stop ends the readback here, and the pages not reached are counted as
    // UNREAD rather than as clean. That distinction is the whole point: an
    // unseen slide is never deleted by the pass that follows, so a stopped
    // read degrades to "we did not look" instead of "there was nothing there".
    if (isStopRequested()) {
      unread += after - start;
      trace("repair", "readback stopped by the user", { from: start, to: after });
      break;
    }
    let page: SlideSnapshot[];
    try {
      page = await boundedRun(`reading slides ${start}-${end - 1} back`, async (context) => {
        const reads = [];
        for (let i = start; i < end; i++) {
          const slide = context.presentation.slides.getItemAt(i);
          slide.shapes.load("items/name");
          // The slide's own id, in the same sync: what a step that writes by index proves the slide is still (`slide-proof.ts`).
          slide.load("id");
          const tags = (
            slide as unknown as {
              tags: { getItemOrNullObject(k: string): { isNullObject: boolean; value: string; load(): void } };
            }
          ).tags;
          let tag: { isNullObject: boolean; value: string; load(): void } | null = null;
          try {
            tag = tags.getItemOrNullObject(DEMO_SLOT_TAG);
            tag.load();
          } catch {
            /* no slide tags on this host — the slide stays unclaimed */
          }
          reads.push({ index: i, slide, shapes: slide.shapes, tag });
        }
        await context.sync();
        return reads.map((r) => {
          const names = r.shapes.items.map((s) => (s as unknown as { name: string }).name);
          const slot = r.tag && !r.tag.isNullObject ? parseSlotTag(r.tag.value) : null;
          const slideId = loadedValue(() => r.slide.id);
          return {
            index: r.index,
            ...(slideId ? { slideId } : {}),
            slot: slot?.i ?? null,
            title: slot?.title ?? null,
            run: slot?.run ?? null,
            shapes: names.length,
            stamped: names.includes(NOT_COMPLETE_NAME),
            grouped: names.includes(GROUP_NAME) || undefined,
            tagged: false,
          } satisfies SlideSnapshot;
        });
      });
    } catch {
      // A page we cannot read is a page we cannot repair. Skipping it is the
      // safe outcome: an unseen slide is never deleted. It IS counted, so the
      // caller can say "could not read N slides" instead of reporting whatever
      // was on them as lost.
      unread += end - start;
      continue;
    }
    pushAll(snapshots, page);
  }
  if (enrich) await enrichSnapshots(snapshots);
  trace("repair", "read the deck back", {
    range: [before, after],
    read: snapshots.length,
    unread,
    // `withSlotTag`, not `tagged`. This counts DEMO_SLOT_TAG — the harness's own
    // bookkeeping about which generated item a slide is — and says nothing about
    // whether a chart carries its config. Under the old name it read as the
    // second thing, and a real run log showing `tagged=38` next to a tag pass
    // reporting 31 looked like two reads of one deck disagreeing. They were
    // counting different tags. A number that answers a question nobody asked,
    // under the name of the question everybody asks, is worse than no number.
    withSlotTag: snapshots.filter((s) => s.slot !== null).length,
  });
  return { snapshots, unread };
}

/**
 * A token identifying ONE run, written into every slide that run adds.
 *
 * Slot indices restart at 0 each run and the demo titles are fixed, so nothing
 * else in a slot tag distinguishes this run's Title slide from the one a run an
 * hour ago left in the same deck. See `SlideSnapshot.run` for what a repair
 * pass does when it cannot tell them apart.
 */
export function newRunId(): string {
  const id = `${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 8)}`;
  mintedRunIds.push(id);
  return id;
}

/** Every run id this pane has minted, in order. Read through `runIdMark` / `runIdsSince`: what a round made. */
const mintedRunIds: string[] = [];

/** Where the list of minted run ids stands now; hand it to `runIdsSince` later to get the ids minted after it. */
export function runIdMark(): number {
  return mintedRunIds.length;
}

/**
 * The run ids minted since `mark` (from `runIdMark`): the runs of ONE round, which is what says a slide is that
 * round's own. A slide pasted in from an earlier round carries a token minted before the mark.
 */
export function runIdsSince(mark: number): Set<string> {
  return new Set(mintedRunIds.slice(mark));
}

/** Passes B and C over a set of snapshots: are they tagged, and how big are their groups. */
export async function enrichSnapshots(snapshots: SlideSnapshot[]): Promise<void> {
  await markTaggedSlides(snapshots);
  await countGroupChildren(snapshots);
}

/** Pass B: does any shape on the slide carry a config tag (i.e. re-editable). */
async function markTaggedSlides(snapshots: SlideSnapshot[]): Promise<void> {
  if (!supports("1.3")) return;
  // Slides whose tag state this pass could not establish, for one more try.
  let undetermined = snapshots;
  for (let attempt = 0; attempt < 2 && undetermined.length; attempt++) {
    undetermined = await tagPass(undetermined, attempt);
  }
  // Still unknown after a second look. NOT "untagged": see `SlideSnapshot.tagRead`.
  for (const s of undetermined) s.tagRead = false;
  if (undetermined.length)
    trace("repair", "tag state undetermined after re-read", {
      slides: undetermined.length,
      indexes: undetermined.map((s) => s.index),
    });
}

/**
 * One sweep of the tag readback. Returns the slides it could NOT determine.
 *
 * The host has been observed answering this read with collections far shorter
 * than the ones pass A had just counted: on a real 38-slide run, page 2 asked
 * about 19 slides carrying 19 shapes and saw 3. Every shape it did see was
 * interrogated correctly, so the tag lookups are sound — it is the shape
 * collection that arrives hollow.
 *
 * Read naively, a hollow collection has no shapes, therefore no tags,
 * therefore "this chart is not re-editable" — and the repair then rewrites 14
 * tags that were already correct. Pass A's count is the check that catches it:
 * a slide that had shapes a moment ago and reports none now has not been read,
 * whatever else is true.
 */
/**
 * The slide indices in a page that came back with no config tag, capped.
 *
 * Pure and exported so the cap and the overflow marker can be tested without a
 * PowerPoint: the interesting case is a page where EVERY slide is untagged, and
 * reaching that through the fake costs a whole hostile-host run.
 */
export function untaggedIndices(
  page: { index: number }[],
  hit: Set<number>,
  cap = UNTAGGED_NAMED,
): (number | string)[] {
  const missing = page.filter((s) => !hit.has(s.index)).map((s) => s.index);
  return missing.length > cap ? [...missing.slice(0, cap), `…+${missing.length - cap} more`] : missing;
}

/** How many untagged slide indices a single trace line names. See `untaggedIndices`. */
const UNTAGGED_NAMED = 12;

async function tagPass(snapshots: SlideSnapshot[], attempt: number): Promise<SlideSnapshot[]> {
  const undetermined: SlideSnapshot[] = [];
  for (let start = 0; start < snapshots.length; start += READBACK_PAGE) {
    const page = snapshots.slice(start, start + READBACK_PAGE).filter((s) => s.shapes > 0);
    if (!page.length) continue;
    // Stopped: every page not reached is undetermined, which is what a page
    // that threw already reports. "We did not check" and "checked, no tag" are
    // different answers and the repair plan acts on them differently.
    if (isStopRequested()) {
      pushAll(
        undetermined,
        snapshots.slice(start).filter((s) => s.shapes > 0),
      );
      trace("repair", "tag pass stopped by the user", { from: start });
      break;
    }
    try {
      const result = await boundedRun(
        `reading chart tags on slides ${page[0]?.index}-${page[page.length - 1]?.index}`,
        async (context) => {
          const perSlide = page.map((s) => {
            const shapes = context.presentation.slides.getItemAt(s.index).shapes;
            shapes.load("items/id,items/type");
            return { want: s, shapes };
          });
          await context.sync();
          const lookups = perSlide.map((p) => {
            // Read the collection ONCE. Asking twice is a second round-trip's
            // worth of answer from a host that has already been observed giving
            // two different ones, and the count below has to describe the same
            // shapes the tags were taken from.
            const items = p.shapes.items;
            return {
              want: p.want,
              seen: items.length,
              // Not a placeholder's: see `isPlaceholderShape`. One rejects the whole
              // sync of a tag read addressed to it, and the page came back
              // undetermined where it carries a chart.
              tags: items
                .filter((shape) => !isPlaceholderShape(shape))
                .map((shape) => {
                  // PRESENCE ONLY, so the KEY is loaded and never the value: a tag may hold 32 MiB, and a deck
                  // from someone else can carry one on every shape, all of it transferred to answer yes or no.
                  const t = shape.tags.getItemOrNullObject(CHART_TAG);
                  t.load("key");
                  return t;
                }),
            };
          });
          await context.sync();
          const hit = new Set<number>();
          const short: SlideSnapshot[] = [];
          let shapesSeen = 0;
          for (const l of lookups) {
            shapesSeen += l.seen;
            if (l.tags.some((t) => !t.isNullObject)) hit.add(l.want.index);
            // Fewer shapes than pass A counted: this slide was not read, so it
            // has told us nothing about its tags either way.
            else if (l.seen < l.want.shapes) short.push(l.want);
            for (const t of l.tags) untrack(t);
          }
          return { hit, short, shapesSeen };
        },
      );
      for (const s of page) if (result.hit.has(s.index)) s.tagged = true;
      pushAll(undetermined, result.short);
      trace("repair", "tag pass over a page", {
        attempt,
        from: page[0]?.index,
        to: page[page.length - 1]?.index,
        slides: page.length,
        shapesExpected: page.reduce((n, s) => n + s.shapes, 0),
        shapesSeen: result.shapesSeen,
        tagsFound: result.hit.size,
        undetermined: result.short.length,
        // WHICH slides came back without a config, not just how many.
        //
        // `tagsFound=14 slides=18` leaves a subtraction and no way to settle it:
        // four slides with no chart tag are either four harness pages that never
        // had one, or four charts that lost theirs, and those want opposite
        // responses. A reader can only tell by opening the deck and counting —
        // which is what this line saves, because a title page and a broken chart
        // do not look alike once you know which slide to look at.
        //
        // Capped, because this runs per page on a deck that can be hundreds of
        // slides and the whole list would bury the run log it shares.
        withoutTag: untaggedIndices(page, result.hit),
      });
    } catch {
      // A page that threw told us nothing at all — every slide on it is
      // undetermined, not untagged.
      pushAll(undetermined, page);
    }
  }
  return undetermined;
}

/**
 * Pass C: how many shapes are inside each slide's SSF Charts group.
 *
 * PAGED, like passes A and B, and it was the one pass that was not. It opened
 * its own context with two syncs for EVERY grouped slide, which made it the
 * most expensive thing the repair does and made `READBACK_TIMEOUT_MS`
 * meaningless in aggregate: the budget is per slide, so sixty grouped slides is
 * ninety minutes of rope with a full ninety seconds left at every step. On a
 * real 38-slide run this pass accounted for a 49-second gap in the log — 43% of
 * the post-insert wall clock — immediately before the tab died.
 *
 * `getCount` is a scalar rather than a load, so the >50-item ceiling
 * (office-js#4272) that sizes `READBACK_PAGE` does not apply to the counts
 * themselves; the `items/name` loads are what the page size is for.
 *
 * A page whose sync faults falls back to one slide at a time, so a single bad
 * slide costs its own measurement rather than the whole page's. Every failure
 * is swallowed either way — `Shape.group` needs PowerPointApi 1.8, and reaching
 * for it on an older host rejects the sync it was queued in.
 */
async function countGroupChildren(snapshots: SlideSnapshot[]): Promise<void> {
  if (!supports("1.8")) return;
  // Leaves groupChildren unset for anything not measured, which planReconcile
  // already treats as "unmeasured" — see its unmeasured rule. Never as "empty".
  const wanted = snapshots.filter((s) => s.grouped);
  for (let from = 0; from < wanted.length; from += READBACK_PAGE) {
    if (isStopRequested()) break;
    const page = wanted.slice(from, from + READBACK_PAGE);
    try {
      await countGroupChildrenPage(page);
      // THE PAGE ANSWERED AND A SLIDE STILL HAS NO COUNT. The group was not in
      // the listing it came back with (a hollow or nameless collection), or its
      // count did not load. As unmeasured as a fault, and it was the one way
      // through here that said nothing. See `keptTwins` for what it costs.
      const silent = page.filter((s) => s.groupChildren === undefined);
      if (silent.length)
        trace("repair", "group children left unmeasured", {
          of: page.length,
          answered: true,
          slides: silent.map((s) => `#${s.index}${s.slot === null ? "" : ` (slot ${s.slot})`}: no count came back`),
        });
    } catch {
      // The page's sync faulted, which says nothing about any individual slide
      // on it. Retry one at a time so one unreadable group does not cost the
      // other nineteen their measurement — and a measurement missing here is
      // what makes the repair pass "fix" a chart that was never broken.
      //
      // NAMED WHEN IT FAILS, and it used to be `.catch(() => {})`. The sentence
      // above is the reason: an unmeasured slide is the input the repair pass can
      // act wrongly on, so which slides went unmeasured is exactly the fact the
      // archive needs. Swallowing stays right — one unreadable group must not
      // stop the sweep — but swallowing silently left `planReconcile` reasoning
      // from an absence nobody could explain afterwards.
      //
      // ONE LINE FOR THE PAGE, not one per slide. A whole page faulting usually
      // means all twenty retries fault too, and twenty trace lines for one
      // mechanism is how a run log stops being read.
      const unmeasured: string[] = [];
      for (const s of page) {
        if (isStopRequested()) break;
        await countGroupChildrenPage([s]).catch((err: unknown) => {
          // BY DECK INDEX, because that is what a snapshot carries and what
          // `planReconcile` keys on — there is no slide id in a `SlideSnapshot`.
          // The slot tag rides along when there is one, since index alone moves
          // if the deck is reordered before anybody reads this.
          unmeasured.push(`#${s.index}${s.slot === null ? "" : ` (slot ${s.slot})`}: ${errorText(err)}`);
        });
      }
      if (unmeasured.length) {
        trace("repair", "group children left unmeasured", { of: page.length, slides: unmeasured });
      }
    }
  }
}

/** One page of pass C: every group's child count in a single context. */
async function countGroupChildrenPage(page: SlideSnapshot[]): Promise<void> {
  const from = page[0]?.index ?? 0;
  const to = page[page.length - 1]?.index ?? from;
  const counts = await boundedRun(`counting chart groups on slides ${from + 1}-${to + 1}`, async (context) => {
    const shapes = page.map((s) => context.presentation.slides.getItemAt(s.index).shapes);
    for (const c of shapes) c.load("items/name");
    await context.sync();
    const queued = shapes.map((c) => {
      const items = loadedItems(c);
      const group = items?.find((sh) => loadedValue(() => (sh as unknown as { name: string }).name) === GROUP_NAME);
      if (!group) return undefined;
      try {
        return (group as unknown as { group: { shapes: { getCount(): { value: number } } } }).group.shapes.getCount();
      } catch {
        return undefined;
      }
    });
    await context.sync();
    return queued.map((c) => (c ? loadedValue(() => c.value) : undefined));
  });
  counts.forEach((n, i) => {
    if (typeof n === "number") page[i].groupChildren = n;
  });
}

/**
 * Delete the NOT COMPLETE banner from a slide. False when there is none, or when `proof` says the slide at this index is not
 * the one the plan profiled (see `slide-proof.ts`): the slide is read and checked in the same run as the delete.
 */
async function deleteStamp(slideIndex: number, proof: SlideProof): Promise<boolean> {
  try {
    return await boundedRun(`removing the banner from slide ${slideIndex + 1}`, async (context) => {
      type Named = { name: string; delete(): void };
      const proven = await proveSlide(context, slideIndex, proof, "items/name");
      if (!proven) return false;
      const shapes = proven as unknown as {
        items: (Named & { group?: { shapes: { items: Named[]; load(p: string): void } } })[];
        load(p: string): void;
      };
      const stamp = shapes.items.find((s) => s.name === NOT_COMPLETE_NAME);
      if (stamp) {
        stamp.delete();
        await context.sync();
        return true;
      }
      // Not on the slide — look inside the chart's group, where an older
      // rescue may have swept it before that code learned to leave the stamp
      // out. Deleting one member leaves the group itself intact.
      const group = shapes.items.find((s) => s.name === GROUP_NAME);
      const inner = group?.group?.shapes;
      if (!inner) return false;
      inner.load("items/name");
      await context.sync();
      const buried = inner.items.find((s) => s.name === NOT_COMPLETE_NAME);
      if (!buried) return false;
      buried.delete();
      await context.sync();
      return true;
    });
  } catch {
    return false;
  }
}

/**
 * Delete one slide by index, in its own settled context — after checking it is
 * still the slide the plan profiled.
 *
 * A plan is a list of positions, decided from a readback taken some round-trips
 * ago. Positions are not identities: the pane does not lock the deck while a
 * repair runs, and nothing stops the user reordering or deleting slides in
 * PowerPoint's own UI between two of the pass's awaited calls. Every other
 * repair re-checks before it acts (`deleteStamp` matches the shape's name);
 * this one, the only irreversible one, took the index on faith.
 *
 * So re-read the slide id, the slot tag and the shape count and compare them with
 * what was profiled (`proveSlide`, the proof every index-addressed step shares).
 * A mismatch refuses the delete — reported as a step the host would not do,
 * which is exactly what it is from the user's side.
 */
async function deleteSlide(index: number, expect?: SlideSnapshot): Promise<boolean> {
  try {
    return await boundedRun(`removing slide ${index + 1}`, async (context) => {
      // The identity that made this slide deletable in the first place, and that it still holds what it held: a slide that
      // gained shapes since the readback is one somebody has been working on. The proof is `slide-proof.ts`'s, shared with the
      // steps that write by index; it LOADS the slot tag proxy rather than merely resolving it (a getItemOrNullObject proxy
      // nobody loads never answers `isNullObject`, which made every guarded delete refuse, silently, on a host that enforces it).
      if (expect && !(await proveSlide(context, index, { expect, counts: [expect.shapes] }, "items/name")))
        return false;
      (context.presentation.slides.getItemAt(index) as unknown as { delete(): void }).delete();
      await context.sync();
      return true;
    });
  } catch {
    return false;
  }
}

/** What a repair actually managed to do. */
export interface ReconcileOutcome {
  /** The deck as it was READ, before any repair — the run's raw evidence. */
  snapshots: SlideSnapshot[];
  plan: ReconcilePlan;
  /** Banners removed, charts re-grouped, slides deleted — all confirmed. */
  applied: { unstamped: number; regrouped: number; deleted: number };
  /** Actions the host refused. The plan is re-runnable; nothing is corrupted. */
  refused: number;
  /**
   * Slides in range the readback could not see at all. Anything on them is
   * reported `lost` for want of evidence, so a non-zero count here is the
   * difference between "the host dropped it" and "we could not look".
   */
  unread?: number;
}

/**
 * Apply a plan. Deletes run last and in descending index order — a plan is
 * written against the deck as it was READ, and removing slide 5 renumbers
 * every slide after it. `planReconcile` guarantees that ordering; this relies
 * on it and would otherwise delete the wrong slides.
 *
 * Every step is best-effort and independent: a refused delete does not stop
 * the next unstamp. Re-running the pass is always safe, which is what makes it
 * usable as a button.
 *
 * EVERY STEP IS ADDRESSED BY INDEX, so every step proves its slide first (`slide-proof.ts`): the slide id, slot tag and run
 * the snapshot holds and the shape count, re-read in the same run as the write. A slide inserted, moved or deleted since the
 * readback leaves an index pointing at another slide, and an unstamp, regroup or retag there would have deleted, grouped or
 * tagged a user's own shapes. A mismatch writes nothing and counts as `refused`. A step with no snapshot to prove against
 * is refused too (a delete without one keeps its old unchecked behaviour, which no caller relies on).
 *
 * The pass changes its own slides between planning and a later step on the same slide, and the proof allows for it: an
 * unstamp removes one top-level shape (or none, when the banner sat inside the group), and a regroup replaces the shape
 * count. Nothing else the pass does changes a slide it later returns to.
 */
export async function applyReconcilePlan(
  plan: ReconcilePlan,
  tagFor: (slot: number) => string | undefined,
  origin: { left: number; top: number } = { left: 60, top: 90 },
  snapshots: SlideSnapshot[] = [],
): Promise<ReconcileOutcome> {
  const applied = { unstamped: 0, regrouped: 0, deleted: 0 };
  let refused = 0;
  /** The shape counts each slide may show now, after this pass's own earlier steps on it. Null: the profiled count is gone. */
  const counts = new Map<number, number[] | null>();
  const proofFor = (index: number): SlideProof | null => {
    const expect = snapshots.find((s) => s.index === index);
    if (!expect) return null;
    if (!counts.has(index)) counts.set(index, [expect.shapes]);
    return { expect, counts: counts.get(index) ?? null };
  };
  for (const action of plan.actions) {
    // Between actions, never inside one. Every action so far has committed and
    // the rest have not been touched — the same boundary the draw loop stops
    // at, and the only one where a repair pass that DELETES slides can be
    // interrupted without leaving the deck half-repaired.
    if (isStopRequested()) {
      trace("repair", "repair pass stopped by the user", { applied: { ...applied }, remaining: plan.actions.length });
      break;
    }
    trace("repair", `applying ${action.kind}`, { index: action.index, slot: action.slot, reason: action.reason });
    if (action.kind === "delete") {
      // Deletes are checked against the snapshot that authorised them. The
      // snapshots are optional, so a caller that passes none still gets the
      // old unchecked behaviour rather than a repair that silently does
      // nothing.
      if (
        await deleteSlide(
          action.index,
          snapshots.find((s) => s.index === action.index),
        )
      )
        applied.deleted++;
      else refused++;
      continue;
    }
    const proof = proofFor(action.index);
    if (!proof) {
      trace("repair", "no readback of this slide to prove it against, so nothing is written", { index: action.index });
      refused++;
    } else if (action.kind === "unstamp") {
      if (await deleteStamp(action.index, proof)) {
        applied.unstamped++;
        const before = counts.get(action.index);
        // The banner was top level (one shape fewer) or buried in the group (the count is as it was): either is this pass's own.
        if (before) counts.set(action.index, [...before, ...before.map((n) => n - 1)]);
      } else refused++;
    } else if (action.kind === "regroup") {
      if (await rescueGroupAndTag(action.index, tagFor(action.slot), origin, proof)) {
        applied.regrouped++;
        counts.set(action.index, null);
      } else refused++;
    } else if (await retagSlideChart(action.index, tagFor(action.slot), proof)) applied.regrouped++;
    else refused++;
  }
  return { snapshots, plan, applied, refused };
}

/**
 * The whole repair: read the deck back, decide, act.
 *
 * Called at the end of a demo run — when the host has finally stopped moving,
 * which is the only moment any of this can be measured — and again, on demand,
 * by the pane's repair action, which is how a deck damaged by an EARLIER run
 * gets fixed without re-inserting anything.
 */
export async function reconcileDeck(
  expected: ExpectedItem[],
  range: { before: number; after: number },
  tagFor: (slot: number) => string | undefined,
  opts: ReconcileOptions = {},
): Promise<ReconcileOutcome> {
  let read = await readAddedSlides(range.before, range.after);
  /**
   * NO SLIDE SHOWS ITS SLOT TAG IS NOT "NO SLIDE CLAIMS A SLOT".
   *
   * The readback asks each slide for its slot tag once, and a null answer reads as
   * "unclaimed" — the same word for a slide that carries none and for one whose
   * tag the host has not published yet. Rounds 487 and 500 read four slides this
   * way (`read 4, withSlotTag 0`): no claims, so no duplicates, so nothing was
   * deleted and the pass reported four slides kept where the same build, minutes
   * later, read all four tags and deleted two. Across 469 passes the archive has
   * not one read-back with slides and no slot tags, so when the run just inserted
   * slides it expects to find claimed and sees none, it asks once more after the
   * settle the count read already uses, and keeps the second answer only if it
   * sees a claim. A slide that really carries no tag costs one wait, and the safe
   * outcome stays the safe one: an unclaimed slide is never deleted.
   */
  if (slotTagsLookUnpublished(read.snapshots, expected)) {
    trace("repair", "no slide shows its slot tag yet — re-reading after a settle", {
      range: [range.before, range.after],
      read: read.snapshots.length,
      expected: expected.length,
      settleMs: COUNT_SETTLE_MS,
    });
    await new Promise((r) => setTimeout(r, COUNT_SETTLE_MS));
    const again = await readAddedSlides(range.before, range.after);
    const claimed = again.snapshots.filter((s) => s.slot !== null).length;
    trace("repair", "the slot tags after a settle", { read: again.snapshots.length, withSlotTag: claimed });
    if (claimed > 0) read = again;
  }
  const plan = planReconcile(read.snapshots, expected, opts);
  // Silent on a healthy pass: every slide in this range was added by the
  // caller's own run, so one carrying a slot tag the run does not claim is the
  // anomaly itself. See `refusedClaims` for the failure that had no record.
  const refused = refusedClaims(read.snapshots, expected, opts);
  if (refused.length)
    trace("repair", "slides in the range carry a slot tag this run does not claim", {
      range: [range.before, range.after],
      run: opts.run ?? null,
      refused: refused.slice(0, 8),
      ...(refused.length > 8 ? { more: refused.length - 8 } : {}),
    });
  // The other half: twins that WERE claimed and were kept rather than deleted,
  // with the facts the evidence rule read. Silent unless the plan kept one.
  const kept = keptTwins(read.snapshots, expected, opts);
  if (kept.length)
    trace("repair", "kept a twin as evidence instead of deleting it", {
      twins: kept.slice(0, 8),
      ...(kept.length > 8 ? { more: kept.length - 8 } : {}),
    });
  return { ...(await applyReconcilePlan(plan, tagFor, { left: 60, top: 90 }, read.snapshots)), unread: read.unread };
}
