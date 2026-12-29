/**
 * Grouping a chart's shapes and writing its tags.
 */
import { trace, tracing } from "../core/trace";
import { loadedValue } from "./office-proxy-read";
import { queueSlideShapeCount, shapeCountOf } from "./draw-debris";
import { errorText } from "./office-error-text";
import { type InsertOptions, type SlideThunk, targetRef, type TargetRef } from "./render-types";
import {
  lastAskFacts,
  type ReReadFacts,
  listingFacts,
  pauseBeforeReRead,
  REREAD_ATTEMPTS,
  timedReReadSync,
  traceColdReRead,
  traceWholeOnRetry,
} from "./group-reread";
import { hostFriction, slideKeyFor, VISIBLE_SLIDE_KEY } from "./run-state";
import { slideIds } from "./deck-slides";
import { syncsOf } from "./host-run";
import { chooseGroupMembers, positionalGuessNamesOurs } from "./group-members";
import { supports } from "./host-support";
import {
  CHART_DRAW_TAG,
  CHART_ORIGIN_TAG,
  CHART_PARTS_TAG,
  CHART_SCENE_TAG,
  CHART_TAG,
  GROUP_NAME,
} from "./chart-tags";
import { applyAltText } from "./shape-draw";
import { abandonedSync, bareSync, boundedSync, isTimeout, settledWithin } from "./host-deadline";
import { ungroupedFallback } from "./ungrouped-fallback";
import { newDrawNonce, tagPartsWithTheirOwner } from "./owner-tags";
import { drawBindingId } from "./anchor-binding";
import { bindingShape, bindTagTarget, mintBindingId } from "./tag-binding";
import { adoptLateGroups, groupLate, type LateChart, type LateGrouped, type WriteGroupTags } from "./group-late";

/** One chart's committed shapes, awaiting grouping and tagging. */
export interface Grouping {
  getSlide: SlideThunk;
  created: PowerPoint.Shape[];
  opts: InsertOptions;
  /**
   * Re-load the slide's shapes right before addGroup and re-resolve ours out of it BY ID. Set it when the created proxies may be
   * stale (they crossed a sync boundary): measured on the web host, addGroup on them silently drops the group.
   */
  refreshShapes?: boolean;
}

/** `["created","refreshed","created"]` → `"created×2, refreshed×1"`. */
function countBy(xs: string[]): string {
  return [...xs.reduce((m, x) => m.set(x, (m.get(x) ?? 0) + 1), new Map<string, number>())]
    .map(([k, n]) => `${k}×${n}`)
    .join(", ");
}

/**
 * What every phase of grouping and tagging reads and writes, per chart by index
 * in `items`. One object, so a phase can live in its own function without the
 * state becoming a dozen parameters.
 */
export interface GroupingRun {
  items: Grouping[];
  /** The shape each chart's tags are written through. */
  tagTargets: (PowerPoint.Shape | undefined)[];
  /** The binding taken on each tag target — see `bindTagTarget`. */
  bindingIds: (string | undefined)[];
  /** WHERE each tag target came from. */
  targetFrom: string[];
  /** Which charts actually ended up as one shape. */
  grouped: Set<number>;
  /** What the pre-grouping re-read named, per chart. */
  freshMembers: Map<number, PowerPoint.Shape[]>;
  /** The charts whose `freshMembers` list is the WHOLE chart. */
  wholeMatch: Set<number>;
  /**
   * Per chart, how many of its shapes no group holds: those a SUBSET group left outside it, or, for a chart that
   * ended up ungrouped, all but its anchor. Which of the two is `grouped` (cleared for an ungrouped chart).
   */
  loose: Map<number, number>;
  /** How many of a chart's shapes, known by id, its last re-read did not list, where that listing agreed with the slide's own count. */
  unlisted: Map<number, number>;
  /** Of the shapes no group holds, how many the last re-read did not list, so that nothing says they sit loose (see `splitLoose`). */
  missing: Map<number, number>;
  /**
   * The charts whose config tag add the host ACCEPTED (queued without throwing) but whose write was never confirmed: the
   * readback queued after it was refused, so nothing says the tag committed, and nothing says it was refused either. A chart
   * absent from here and not tagged had its write REFUSED (the add itself threw, or the sync that carried it was rejected).
   */
  unconfirmed: Set<number>;
  /**
   * The charts whose grouping sync was never ANSWERED (it timed out): silence is not a refusal, the group may land after the tags are
   * written on the anchor, and then holds the anchor and the only config in a group nothing finds (`adoptUnansweredGroups`).
   */
  groupUnanswered?: Set<number>;
  /** The settle of that sync, for waiting on its late answer. */
  groupSettle?: Promise<void> | null;
}

/**
 * One chart's answer to the pre-grouping re-read: record what it says in
 * `freshMembers` and `wholeMatch`, and say whether it is worth asking again.
 *
 * Returns true to put the chart back in the next attempt's `pending` list —
 * an empty, zero-match or short answer on an attempt that is not the last.
 * `items` is what the slide's shape collection listed.
 */
function judgeReRead(
  context: PowerPoint.RequestContext,
  run: GroupingRun,
  entry: { it: Grouping; i: number },
  items: PowerPoint.Shape[],
  o: { attempt: number; lastAttempt: boolean; readFacts: ReReadFacts; count?: { value: number } },
): boolean {
  const { it, i } = entry;
  const { attempt, lastAttempt, readFacts } = o;
  const { freshMembers, wholeMatch } = run;
  // A slide we just drew onto cannot be empty, so an empty answer is the host reading short.
  run.unlisted.delete(i);
  if (!items?.length && it.created.length) {
    // Counted and traced only once the retry has run out: an empty first answer that a settled re-read fills in is not a fault,
    // and `emptyReReads` is read as a per-round friction number.
    if (!lastAttempt) {
      traceColdReRead("empty", i, it.created, items, readFacts);
      return true;
    }
    hostFriction.emptyReReads += 1;
    trace("group", "the re-read before grouping came back empty", {
      index: i,
      drew: it.created.length,
      // The sync count of this context: the deck-wide update runs every chart through one.
      contextSyncs: syncsOf(context),
      // An empty read has survived a settle delay, so it is not the host still catching up.
      afterRetry: true,
      ...lastAskFacts(readFacts),
    });
    return false;
  }
  // By ID, which is exact and works on any slide, not only one this run added blank.
  const byId = new Map<string, PowerPoint.Shape>();
  // Read through `loadedValue`: on a host a shape whose id was never loaded throws `PropertyNotLoaded`, and an unresolved id is the
  // case this join must survive.
  for (const sh of items) {
    const id = loadedValue(() => sh.id);
    if (id) byId.set(id, sh);
  }
  const matched = it.created
    .map((sh) => {
      const id = loadedValue(() => sh.id);
      return id ? byId.get(id) : undefined;
    })
    .filter(Boolean);
  const unlisted = (id: string | undefined) => !!id && !byId.has(id);
  // A listing says what is NOT on the slide only if it agrees with the slide's own count, and only of a shape whose id is known.
  if (shapeCountOf(o.count) === items.length)
    run.unlisted.set(i, it.created.filter((sh) => unlisted(loadedValue(() => sh.id))).length);
  // A zero match is asked again too: a single-batch chart loads its ids in the sync that creates them and re-reads on the next, so
  // either side of the join may still be unresolved. The pause is spent only on a chart that was about to be declined.
  if (!matched.length && !lastAttempt) {
    traceColdReRead("zero-match", i, it.created, items, readFacts);
    return true;
  }
  if (matched.length === it.created.length) {
    // Same order as `created`: index 0 stays the anchor, which `ungroupedFallback` relies on.
    freshMembers.set(i, matched as PowerPoint.Shape[]);
    wholeMatch.add(i);
    if (attempt > 0) traceWholeOnRetry(i, it.created.length, readFacts);
  } else if (matched.length) {
    // Ask again first: a partial match is the same unfinished read as an empty one. Only a settled re-read that says it twice is
    // a real trade.
    if (!lastAttempt) {
      traceColdReRead("short", i, it.created, items, readFacts, matched.length);
      return true;
    }
    // A partial match is GROUPED, deliberately: declining costs the chart its config. Measured over the round archive, 1 of 64
    // grouped charts lost its tag against 41 of 62 ungrouped ones, because the tag lands on a group handle and this host refuses
    // a `created` one. The price is that shapes the host withheld stay loose inside the chart's box and stay behind when it is dragged.
    //
    // The stranded ids are not written to the parts tag: the only ids held for them came from creation, which this host has been seen
    // not to answer to, and an unconfirmed id in a list the update deletes by is a data loss.
    //
    // Not falling through to the positional rule below: it is safe only when NOTHING matched by id, otherwise "the last N" can
    // reach past the chart into the user's shapes and group them in, to be deleted with the chart.
    //
    // The group must hold a strict majority of the chart: one shape grouped with twenty-three loose saves the config and destroys
    // the object.
    const majority = matched.length * 2 > it.created.length;
    // NOT added to `wholeMatch`: this list is a subset, so the parts tag
    // and the single-member tag swap must go on using `created`.
    if (majority) freshMembers.set(i, matched as PowerPoint.Shape[]);
    hostFriction.shortReReads += 1;
    trace("group", "the re-read matched only some of the chart's shapes", {
      index: i,
      drew: it.created.length,
      matched: matched.length,
      // Which side of the majority bound the chart fell.
      grouping: majority ? "the subset the host named" : "nothing — the host named too little of the chart",
      contextSyncs: syncsOf(context),
      afterRetry: true,
      ...lastAskFacts(readFacts),
    });
  } else if (!matched.length) {
    // Said out loud: a zero match reads like an empty re-read in the log, and they want different fixes (a host that lists nothing
    // against one that lists shapes under ids we cannot join to).
    hostFriction.unmatchedReReads += 1;
    trace("group", "the re-read named none of the chart's shapes", {
      index: i,
      drew: it.created.length,
      listed: items.length,
      // How many of OUR shapes could offer an id to match on: 0 means the join failed on our side.
      withOwnId: it.created.filter((sh) => loadedValue(() => sh.id)).length,
      contextSyncs: syncsOf(context),
      afterRetry: true,
      // What it listed instead, and how fast.
      ...lastAskFacts(readFacts),
      ...listingFacts(it.created, items),
    });
    // The positional rule is the last resort for a host that will not read ids back, and fires only when NOTHING matched.
    if (items.length >= it.created.length) {
      const chose = items.slice(items.length - it.created.length);
      // Which shapes the guess picked: it has been seen picking ANOTHER chart's, because the listing was one grouping-event stale
      // and its tail named the previous chart. The ids are traced as evidence, not as a verdict.
      const mine = it.created.map((sh) => loadedValue(() => sh.id) ?? null);
      const chosenIds = chose.map((sh) => loadedValue(() => sh.id) ?? null);
      trace("group", "the positional guess picked the tail of the listing", {
        index: i,
        mine,
        chose: chosenIds,
        listed: items.length,
      });
      // Refuse when we HAVE our ids and the guess picked none of them. Measured: the stale tail was the previous chart's shapes, already
      // absorbed into its group, so addGroup threw. Had they still been loose, the same guess would succeed silently, group another
      // chart's shapes under this chart's name and write them into its parts tag. An ungrouped chart is a known, recoverable state.
      // With none of our ids to check against, the positional rule stands.
      if (!positionalGuessNamesOurs(mine, chosenIds)) {
        trace("group", "not grouping: the positional guess named no shape of ours", {
          index: i,
          mine,
          chose: chosenIds,
          listed: items.length,
        });
      } else {
        freshMembers.set(i, chose);
        // A guess is not a match and is never written down as the chart's parts, so not in `wholeMatch`, which feeds the parts tag,
        // the owner tags and the next Update's deletes. With no id of ours to check, the tail of the listing is whatever was drawn
        // last: for two charts drawn in one batch it is the SECOND chart's shapes for both, and an Update of either deleted the
        // other's chart. The parts tag falls back to `created`; a wrong guess leaves strays, which a list could not.
      }
    }
  }
  return false;
}

/**
 * Re-read the slide's shape collection before grouping, and re-resolve our own
 * shapes out of it BY ID — see `Grouping.refreshShapes`. Asks again after a
 * pause for the charts whose answer came back short or empty.
 *
 * Returns whether the whole read FAULTED, which the observation pass at the end
 * needs to know. Best-effort throughout: a fault is traced and swallowed.
 */
async function reReadBeforeGrouping(
  context: PowerPoint.RequestContext,
  run: GroupingRun,
  refresher: { it: Grouping; i: number }[],
  startedAt: number,
): Promise<boolean> {
  const { wholeMatch } = run;
  try {
    // Inside the try, all of it: resolving the collections and queueing their loads can throw synchronously (a host handing back
    // something without `.load`, seen on the web as "e.load is not a function"), which would fail the whole update of a chart whose
    // shapes had already committed.
    //
    // Asked up to REREAD_ATTEMPTS + 1 times, pausing between (see `REREAD_RETRY_MS`): this host does not populate a freshly
    // materialised slide's shape collection straight away. Measured before the retry: a chart drawn onto a slide this run just
    // added was grouped 1% of the time, against 99% on a slide that already had shapes.
    //
    // `pending` carries the charts whose answer was short or empty; anything that matched is out after the first pass.
    //
    // A fresh slide handle per attempt from `it.getSlide()`: Office.js has rewritten the previous attempt's slide path to
    // `slides.getItem(id)`, and this host refuses shapes hanging off that (the draw loop takes a fresh proxy per batch for the same
    // reason; see SlideThunk).
    let pending = refresher;
    for (let attempt = 0; pending.length && attempt <= REREAD_ATTEMPTS; attempt++) {
      const lastAttempt = attempt === REREAD_ATTEMPTS;
      if (attempt > 0) {
        const slides = countBy(pending.map(({ it }) => slideKeyFor(it.opts, it.getSlide)));
        await pauseBeforeReRead(attempt, pending.length, slides);
      }
      for (const { it } of pending) await it.getSlide.prove?.();
      const collections = pending.map(({ it }) => it.getSlide().shapes);
      const retry: typeof pending = [];
      // `items/id`, named: a bare `load("items")` loads the collection and not its items' properties, and `id` is all this block
      // reads. The suite pins it (`never loads a bare items`).
      for (const c of collections) c.load("items/id");
      // The slide's own count, in the same sync: a listing is evidence of what is NOT on the slide only if it agrees with it.
      const counts = pending.map(({ it }) => queueSlideShapeCount(it.getSlide));
      const readFacts = await timedReReadSync(context, attempt, startedAt, pending.length);
      pending.forEach((entry, k) => {
        if (
          judgeReRead(context, run, entry, collections[k].items, { attempt, lastAttempt, readFacts, count: counts[k] })
        )
          retry.push(entry);
      });
      // Counts the charts a settled re-read repaired, by outcome (came back whole) and not by absence from `retry`: on the last
      // attempt nothing goes round again, so a chart whose re-read named none of its shapes would be booked as repaired. A majority
      // subset is grouped but is not repaired.
      if (attempt > 0) hostFriction.reReadsRepaired += pending.filter(({ i }) => wholeMatch.has(i)).length;
      pending = retry;
    }
    return false;
  } catch (err) {
    // Say so: `refreshed=0` is the same for a refresh that THREW and one that matched nothing, and they want different fixes.
    trace("group", "the re-read before grouping faulted", {
      charts: refresher.length,
      error: errorText(err),
    });
    return true;
  }
}

/**
 * Queue one chart's `addGroup`, or undefined when the host throws at it. Its own try, because a synchronous throw for the second
 * chart would otherwise unwind the loop after the first chart's `addGroup` was queued: that chart would be grouped on the slide and
 * reported ungrouped. A chart whose own call throws is left ungrouped; the others carry on.
 */
function queueAddGroup(
  it: Grouping,
  choice: { use: "ids"; ids: string[] } | { use: "created" },
  index: number,
): { group: PowerPoint.Shape; members: PowerPoint.Shape[] } | undefined {
  try {
    const members =
      choice.use === "ids" ? choice.ids.map((id) => it.getSlide().shapes.getItemOrNullObject(id)) : it.created;
    const group = (
      it.getSlide().shapes as unknown as { addGroup(items: PowerPoint.Shape[]): PowerPoint.Shape }
    ).addGroup(members);
    return { group, members };
  } catch (err) {
    trace("group", "addGroup threw for this chart — leaving it ungrouped, the others carry on", {
      index,
      slide: slideKeyFor(it.opts, it.getSlide),
      error: errorText(err),
    });
    return undefined;
  }
}

/**
 * How many of a chart's shapes sit loose beside its tag target when no group holds them (the anchor is not one).
 * Whether the anchor is loose too depends on whether its settings were saved, which this does not know: the notes say it
 * from the target's `lost` (`looseAsCounted`).
 */
function shapesBesideTheAnchor(it: Grouping): number {
  return Math.max(0, it.created.length - 1);
}

/**
 * Record `n` shapes no group holds: loose on the slide, but for the ones the chart's last re-read did not list. Those may never have
 * landed (a draw the host answered with ids and never kept), so they are not called loose; a host that lists late looks the same.
 */
function splitLoose(run: GroupingRun, it: Grouping, i: number, n: number): void {
  const missing = Math.min(n, run.unlisted.get(i) ?? 0);
  if (n - missing) run.loose.set(i, n - missing);
  else run.loose.delete(i);
  if (missing) run.missing.set(i, missing);
}

/**
 * Group each chart's shapes, and make the group (or, where the host would not
 * group, the best handle left) its tag target. Grouping is PowerPointApi 1.8+;
 * the caller has checked.
 */
async function groupChartShapes(
  context: PowerPoint.RequestContext,
  run: GroupingRun,
  groupable: { it: Grouping; i: number }[],
): Promise<void> {
  const { items, tagTargets, targetFrom, grouped, freshMembers } = run;
  const took: { index: number; drew: number; took: number; by: string }[] = [];
  try {
    for (const { it } of groupable) await it.getSlide.prove?.();
    for (const { it, i } of groupable) {
      // Members re-resolved in this batch, off a slide handle taken in this batch, never the proxies the re-read handed back a sync
      // ago: a proxy carries its parent's path, which Office.js has by now rewritten to `slides.getItem(id)`, and a real host refused
      // every member hanging off that handle (5010 on `shapes.getItem`). `settleAndTagChart` uses the same access.
      const refreshed = freshMembers.get(i);
      const choice = chooseGroupMembers({
        refreshedIds: refreshed?.map((s) => loadedValue(() => s.id)),
        askedForRefresh: !!it.refreshShapes,
      });
      // Nothing safe to group with: leave the chart loose and let the tag path have its turn. Grouping through a refused handle costs
      // both, because `addGroup` throws and takes the batch's tagging with it.
      if (choice.use === "none") {
        trace("group", "not grouping: no member handle this host will accept", {
          index: i,
          refreshed: refreshed?.length ?? 0,
          // Which slide, so a lost config can be joined to the slide it sat on.
          slide: slideKeyFor(it.opts, it.getSlide),
        });
        splitLoose(run, it, i, shapesBesideTheAnchor(it));
        continue;
      }
      const queued = queueAddGroup(it, choice, i);
      if (!queued) {
        splitLoose(run, it, i, shapesBesideTheAnchor(it));
        continue;
      }
      const { group, members } = queued;
      group.name = GROUP_NAME;
      // Alt text on the group, queued in this grouping sync so a screen reader announces the chart.
      applyAltText(group, it.opts);
      tagTargets[i] = group;
      targetFrom[i] = "group";
      grouped.add(i);
      took.push({ index: i, drew: it.created.length, took: members.length, by: choice.use });
      // A group that holds fewer shapes than the chart drew leaves the rest loose beside it, whatever the chart
      // then reports: counted here, where both numbers are known, and carried out for the caller to say.
      if (members.length < it.created.length) splitLoose(run, it, i, it.created.length - members.length);
    }
    await boundedSync(context, "grouping the chart's shapes");
    // After the sync, so the line reports an outcome. `partial` and `left=<chart>:<count>` say how many shapes a subset group left
    // loose inside the chart's own box.
    if (took.length) {
      const partial = took.filter((t) => t.took < t.drew);
      trace("group", "grouped the chart's shapes", {
        charts: took.length,
        partial: partial.length,
        ...(partial.length ? { left: partial.map((t) => `${t.index}:${t.drew - t.took}`).join(",") } : {}),
        by: [...new Set(took.map((t) => t.by))].join(","),
      });
    }
  } catch (err) {
    /* grouping failed — shapes stay ungrouped, charts are already on the slide */
    if (isTimeout(err)) {
      run.groupUnanswered = new Set(groupable.map(({ i }) => i));
      run.groupSettle = abandonedSync();
    }
    // The sync that commits the groups failed: none of the charts queued for it grouped, so each one's shapes sit
    // loose, and the note has to say so (the group that would have held them is gone, so no subset count stands).
    for (const i of grouped) splitLoose(run, items[i], i, shapesBesideTheAnchor(items[i]));
    // Re-resolved by id off a slide handle taken now: `freshMembers[0]` has its parent rewritten to `slides.getItem(id)`, the handle
    // whose refusal just failed the grouping (measured: InvalidParam on the group, then "Cannot read properties of undefined
    // (reading 'add')" on the tag). Only the id crosses; where it cannot be read the proxy is the last offer, and the settle gets the
    // last word.
    for (const { i } of groupable) {
      const fresh = freshMembers.get(i)?.[0];
      const id = fresh ? loadedValue(() => fresh.id) : undefined;
      const byId = typeof id === "string" && id;
      tagTargets[i] = byId
        ? (items[i].getSlide().shapes.getItemOrNullObject(id) as PowerPoint.Shape)
        : (fresh ?? items[i].created[0]);
      targetFrom[i] = byId ? "by-id" : fresh ? "refreshed" : "created";
    }
    grouped.clear();
  }
}

/**
 * Queue a draw nonce on a chart's anchor, in the config tag's own sync, so it costs none and needs no second lookup of
 * the anchor: the host that refuses a by-id lookup (the web host's usual refusal) still takes it, and the target the
 * run hands back can name it. A chart with a parts list (ungrouped) has its parts tagged with the same nonce afterwards
 * (`tagPartsWithTheirOwner`), only once this sync landed.
 */
function addDrawNonce(
  target: PowerPoint.Shape,
  i: number,
  pending: Map<number, string>,
  nonce: string | undefined,
): void {
  if (!nonce) return;
  target.tags.add(CHART_DRAW_TAG, nonce);
  pending.set(i, nonce);
}

/**
 * Write each chart's config, parts and scene tags, then its origin tag, adding
 * the charts whose config tag COMMITTED to `taggedOk`. Tags are PowerPointApi
 * 1.3+; the caller has checked.
 */
export async function writeChartTags(
  context: PowerPoint.RequestContext,
  run: GroupingRun,
  taggable: { it: Grouping; i: number; target: PowerPoint.Shape | undefined }[],
  partsJson: (string | undefined)[],
  taggedOk: Set<number>,
  nonces: Map<number, string>,
): Promise<void> {
  const { bindingIds, targetFrom } = run;
  /** The nonce each chart's config sync carries, kept only for the charts whose sync landed. */
  const pending = new Map<number, string>();
  /** Charts whose tag writes were successfully QUEUED — see the loop below. */
  const queued: typeof taggable = [];
  try {
    for (const t of taggable) {
      const { it, i, target } = t;
      // Per chart: a real host answered `target.tags` as undefined ("Cannot read properties of undefined (reading 'add')") on a chart
      // whose grouping had just been refused with 5010, and that synchronous throw escaped the loop and cost every later chart its config.
      let configQueued = false;
      try {
        // Before the tag write, in this batch, while `target` is still the live proxy that drew the shape: a binding taken here is a
        // handle the settle can use later that is neither an id nor a collection read (`bindTagTarget`). Best-effort.
        // The nonce first, so the binding's id can say which chart it is (`anchor-binding.ts`): the chart finds it again from its own
        // slide and nonce after a reopen, and a redraw deletes it with the anchor it replaces. No sync is added.
        const nonce = newDrawNonce();
        const slide = slideKeyFor(it.opts, it.getSlide);
        const derived = slide === VISIBLE_SLIDE_KEY ? undefined : drawBindingId(slide, nonce);
        bindingIds[i] = derived ?? mintBindingId();
        if (!bindTagTarget(context, target!, bindingIds[i]!)) bindingIds[i] = undefined;
        target!.tags.add(CHART_TAG, it.opts.tagData!);
        configQueued = true;
        // The rest of an ungrouped chart travels with the tagged shape, so an in-place update can delete all of it (CHART_PARTS_TAG).
        if (partsJson[i]) target!.tags.add(CHART_PARTS_TAG, partsJson[i]!);
        addDrawNonce(target!, i, pending, nonce);
        // What this chart was drawn from, so its next update can tell a scene it can diff from one it only thinks it can (CHART_SCENE_TAG).
        if (it.opts.sceneTag) target!.tags.add(CHART_SCENE_TAG, it.opts.sceneTag);
        target!.load("id,left,top");
        queued.push(t);
      } catch (err) {
        // The add was taken and a later queueing step threw: written, not confirmed, and not refused.
        if (configQueued) run.unconfirmed.add(i);
        trace("group", "a chart's tag could not even be queued", {
          index: i,
          from: targetFrom[i],
          // See the `not grouping` line: the slide is what turns a lead about
          // `NNN#0` ids into a join.
          slide: slideKeyFor(it.opts, it.getSlide),
          error: errorText(err),
        });
      }
    }
    if (!queued.length) throw new Error("no chart's tag could be queued");
    await boundedSync(context, "writing the chart's config tag");
    // The config tag is on the slide from here. The origin tag below is a separate sync and a separate risk (losing it costs drag
    // tracking, not re-editability), so `tagged` is decided at THIS line.
    for (const { i } of queued) {
      taggedOk.add(i);
      const drawn = pending.get(i);
      if (drawn) nonces.set(i, drawn);
    }
    // The successes per target route: the failure line alone gives no rate.
    {
      const per: Record<string, number> = {};
      for (const { i } of queued) per[String(targetFrom[i])] = (per[String(targetFrom[i])] ?? 0) + 1;
      trace("group", "config tags written, by target route", { charts: queued.length, from: per });
    }

    // The frame origin the chart was drawn at AND the position its tagged shape ended up at (the anchor): an update re-renders at the
    // origin shifted by how far the shape has moved since, so it lands where the user last left the chart. The anchor is knowable
    // only once the sync above has resolved the shape, hence a second round-trip, batched across charts.
    //
    // Its own try: the config tag committed one sync ago and `taggedOk` says so, so a failed origin write must not report the charts
    // as "not re-editable". A host that starts refusing mid-pass lands the config and fails the origin as its common case.
    //
    // Written through the binding where there is one: the origin needs the loaded position, so it is written after that load resolved
    // `target` into `shapes.getItem(id)`, the handle this host refuses. Measured: once the config tag went through a binding, the
    // origin tag took eight or nine 5010s a round, on roughly half the charts drawn. Falls back to `target` without a binding
    // (below 1.8, or the host refused it).
    try {
      for (const { it, target, i } of queued) {
        const bid = bindingIds[i];
        const via = bid ? bindingShape(context, bid) : undefined;
        (via ?? target)!.tags.add(
          CHART_ORIGIN_TAG,
          // The position still comes from the loaded target; only the write moves to the unresolved handle.
          JSON.stringify([it.opts.left ?? 60, it.opts.top ?? 90, target!.left, target!.top]),
        );
      }
      await boundedSync(context, "writing the chart's origin tag");
    } catch (err) {
      // An update re-renders at the recorded origin and cannot shift it by how far the user dragged the chart since. The chart is
      // still re-editable.
      trace("group", "origin tag lost — the chart is re-editable but an update may not follow a drag", {
        charts: queued.length,
        from: countBy(queued.map((t) => targetFrom[t.i])),
        error: errorText(err),
      });
    }
  } catch (err) {
    // The sync that carried the writes was rejected (`queued` is not empty): refused, whatever was queued with them.
    // A sync that never ANSWERED (a timeout) is not a rejection: those writes may have landed, so they stay unconfirmed.
    if (queued.length) {
      if (isTimeout(err)) for (const { i } of queued) run.unconfirmed.add(i);
      else run.unconfirmed.clear();
    }
    // The charts are on the slide but carry no config. No retry on purpose: a retry against a host that just dropped a sync is how
    // duplicate slides happened. The settled repair pass plans a `retag` from evidence instead.
    trace("group", "tagging failed — charts are not re-editable until repaired", {
      charts: queued.length || taggable.length,
      // `targetFrom`: which of four handles the write went through.
      from: countBy((queued.length ? queued : taggable).map((t) => targetFrom[t.i])),
      // The slides this batch was writing to, deduplicated: the batch covers several charts.
      slides: [...new Set((queued.length ? queued : taggable).map((t) => slideKeyFor(t.it.opts, t.it.getSlide)))].join(
        ",",
      ),
      error: errorText(err),
    });
  }
}

/**
 * Group the inserted shapes and persist the config tag for ANY number of charts: grouping in one sync, tagging in a second.
 *
 * The ORDER of the syncs matters. A host that lacks grouping (PowerPoint on the web) or tags must never roll back committed shapes,
 * so they are committed (a prior context.sync) before this runs and group and tag get their own syncs after. Round-trips must not
 * scale with the chart count. If the grouping sync fails, every chart in the batch stays ungrouped, though all are on the slide.
 */
export async function groupAndTagAll(
  context: PowerPoint.RequestContext,
  items: Grouping[],
): Promise<
  {
    target?: TargetRef;
    partIds?: string[];
    grouped?: boolean;
    tagged?: boolean;
    tagUnconfirmed?: true;
    bindingId?: string;
    /** The draw nonce the anchor now holds: the target's `nonce`. Absent when none was written. */
    nonce?: string;
    /** The grouping sync was never answered and no group was found: the group may land later, and the chart may not be editable. */
    groupUnconfirmed?: true;
    loose?: number;
    looseUngrouped?: true;
    /** Shapes of the chart the slide's listing did not show: not loose, not there (`splitLoose`). */
    missing?: number;
    /** The parts list could not be written once the settle wrote the config (`keepPartsListed`), or its write was not answered. */
    partsUnlisted?: true;
    partsUnlistedUnknown?: true;
  }[]
> {
  const tagTargets = items.map((it) => it.created[0] as PowerPoint.Shape | undefined);
  /**
   * The binding taken on each chart's tag target, so the settle can reach a
   * chart this host will not name. Undefined where the host refused the binding
   * or is below 1.8 — see `bindTagTarget`.
   */
  const bindingIds: (string | undefined)[] = items.map(() => undefined);
  /**
   * WHERE each tag target came from, so a failed tag write says which handle it went through:
   *   created    the proxy that drew the shape, never loaded: the host takes writes through it however old it is
   *   refreshed  the pre-grouping re-read, resolved by a `load()` and so rewritten to `shapes.getItem(id)`
   *   group      the group made in the grouping batch, never loaded
   *   by-id      an explicit `getItemOrNullObject(id)` lookup
   * `refreshed` and `by-id` are the resolved pair this host refuses; `created` and `group` are not.
   */
  const targetFrom = items.map(() => "created");
  // Which charts actually ended up as one shape. The rest hang everything the group would have carried off their first shape.
  const grouped = new Set<number>();
  // Grouping is PowerPointApi 1.8+; skip entirely where unsupported.
  const groupable = items
    .map((it, i) => ({ it, i }))
    .filter(({ it }) => it.opts.group !== false && it.created.length > 1);
  // Re-load shape collections for the items that asked to refresh, in one sync, then re-resolve our shapes out of each BY ID (see
  // Grouping.refreshShapes).
  //
  // Not just the groupable ones: a degraded picture is a single shape and went to the tag step holding its creation proxy, which the
  // web host rejected (InvalidParam 5010 on `shapes.getItem`). The stale-proxy trap is not about grouping but about using a proxy
  // across a sync, and tagging does that too.
  //
  // Only the items that ASKED: a re-read costs a round trip, and this host answers it short or empty often enough that an unneeded
  // one can LOSE a group (see `needsPreGroupRefresh`).
  const refresher = items.map((it, i) => ({ it, i })).filter(({ it }) => it.refreshShapes);
  const freshMembers = new Map<number, PowerPoint.Shape[]>();
  /**
   * The charts whose member list is the WHOLE chart, as against a subset the host named. Grouping accepts either; two readers want
   * only the whole list. `ungroupedFallback` builds the parts tag off it (a short parts tag on an ungrouped chart is worse than none:
   * the next update would leave the unlisted shapes behind), and the single-member tag-target swap assumes `fresh[0]` is the anchor.
   */
  const wholeMatch = new Set<number>();
  /** When the re-read began, so every line it writes says how long after. */
  const startedAt = Date.now();

  const loose = new Map<number, number>();
  const missing = new Map<number, number>();
  const unconfirmed = new Set<number>();
  const run: GroupingRun = {
    items,
    tagTargets,
    bindingIds,
    targetFrom,
    grouped,
    freshMembers,
    wholeMatch,
    loose,
    unlisted: new Map(),
    missing,
    unconfirmed,
  };
  const reReadFaulted = refresher.length ? await reReadBeforeGrouping(context, run, refresher, startedAt) : false;

  // A refreshed single shape is the tag target from here; grouped items get the group instead. Whole matches only: `fresh[0]` is the
  // anchor only when the list is the chart. Unreachable while the majority bound above stands (a one-member subset can only be a
  // majority of a one-member chart, which is a whole match); it guards the bound moving.
  for (const [i, fresh] of freshMembers)
    if (fresh.length === 1 && wholeMatch.has(i)) {
      tagTargets[i] = fresh[0];
      targetFrom[i] = "refreshed";
    }
  if (groupable.length && supports("1.8")) {
    await groupChartShapes(context, run, groupable);
  }
  const partsJson = await ungroupedFallback(context, items, tagTargets, grouped, freshMembers, wholeMatch);
  // Tags are PowerPointApi 1.3+; keep the chart re-editable where supported.
  const taggable = items
    .map((it, i) => ({ it, i, target: tagTargets[i] }))
    .filter((t) => t.it.opts.tagData && t.target);
  // Which items' config tag COMMITTED. Not "was queued": the queue is where
  // this silently failed before, and the caller reports this number.
  const taggedOk = new Set<number>();
  /** The draw nonce each chart's anchor holds, by index, for the charts it was written for. */
  const nonces = new Map<number, string>();
  if (taggable.length && supports("1.3")) await writeChartTags(context, run, taggable, partsJson, taggedOk, nonces);
  // Which chart drew each part, now the anchor's id is known: see CHART_OWNER_TAG.
  for (const [i, n] of await tagPartsWithTheirOwner(context, items, tagTargets, partsJson, taggedOk, nonces))
    nonces.set(i, n);
  // Whatever the tagging sync did not resolve is asked for once more, on its own: an untagged chart, a host below 1.3 and every chart
  // of a run whose tagging threw hold a proxy that was never loaded. One extra round-trip, only when something is missing.
  const unresolved = items.map((_, i) => i).filter((i) => tagTargets[i] && !targetRef(tagTargets[i]));
  if (unresolved.length) {
    try {
      for (const i of unresolved) tagTargets[i]!.load("id,left,top");
      await boundedSync(context, "reading back where the charts landed");
    } catch {
      /* the host would not say where they are — the caller keeps its old target */
    }
  }
  // GROUP LATE: a chart whose re-read never listed it and that is loose now, tagged, gets one more try in a context of its own.
  // First, so that a grouping sync of its own that got no answer is looked for with the others.
  const late = await groupLateWhereTheDrawingContextCouldNot(run, {
    candidates: (reReadFaulted ? [] : refresher).filter(({ i }) => !run.groupUnanswered?.has(i)),
    tagTargets,
    taggedOk,
    nonces,
    wholeMatch,
    grouped,
  });
  const adopted = await adoptUnansweredGroups(run, { taggedOk, nonces });
  for (const [i, found] of adopted.found) late.set(i, found);
  for (const [i] of late) {
    // Exactly an ordinary grouped chart from here: the group is the anchor, there is no parts list and no loose shape.
    partsJson[i] = undefined;
    grouped.add(i);
    loose.delete(i);
    missing.delete(i);
    bindingIds[i] = undefined;
    targetFrom[i] = "late group";
    const n = late.get(i)?.nonce;
    if (n) nonces.set(i, n);
    else nonces.delete(i);
  }
  // Observation only, and only while tracing: one listing of each loose chart's slide after its tags, to tell a view that cleared
  // with time from one the tag batch (it opens with `bindings.add`) cleared. Last in the run, so no write of ours follows it. Not
  // after a re-read that faulted: that chart was never shown stale.
  await lookAfterTheTags(context, reReadFaulted ? [] : refresher, { wholeMatch, grouped, taggedOk, startedAt });
  return items.map((_, i) => ({
    // Resolved to plain values HERE, inside the context that can still read them.
    target: late.get(i)?.target ?? targetRef(tagTargets[i]),
    partIds: partsJson[i] ? (JSON.parse(partsJson[i]!) as string[]) : undefined,
    grouped: grouped.has(i),
    // How many of the chart's shapes no group holds: those a subset group left outside it, or, for a chart whose
    // addGroup or grouping sync failed, all but its anchor. Not set for a chart grouping was never tried on.
    // `looseUngrouped` says which: the shapes of an ungrouped chart are on its parts list (or flagged `partsUnlisted`),
    // so they are for THIS operation's note and are not unlisted leftovers a later Update should count.
    ...(loose.get(i) ? { loose: loose.get(i), ...(grouped.has(i) ? {} : { looseUngrouped: true as const }) } : {}),
    ...(missing.get(i) ? { missing: missing.get(i) } : {}),
    tagged: taggedOk.has(i),
    ...(nonces.has(i) ? { nonce: nonces.get(i) } : {}),
    // The config add was queued and its readback refused: not refused, not confirmed (see `GroupingRun.unconfirmed`).
    ...(unconfirmed.has(i) && !taggedOk.has(i) ? { tagUnconfirmed: true as const } : {}),
    ...(adopted.unsure.has(i) ? { groupUnconfirmed: true as const } : {}),
    // Carried out so the settle can reach a chart whose tag was refused. Only
    // ever set where the host took the binding; see `bindTagTarget`.
    bindingId: bindingIds[i],
  }));
}

/** The tag writer the late stage uses: the ordinary one, handed the group and a run of its own. */
const writeGroupTags: WriteGroupTags = async (context, group, chart, getSlide) => {
  const it: Grouping = { getSlide, created: [group], opts: chart.opts, refreshShapes: false };
  const run: GroupingRun = {
    items: [it],
    tagTargets: [group],
    bindingIds: [undefined],
    targetFrom: ["group"],
    grouped: new Set([0]),
    freshMembers: new Map(),
    wholeMatch: new Set(),
    loose: new Map(),
    unlisted: new Map(),
    missing: new Map(),
    unconfirmed: new Set(),
  };
  const taggedOk = new Set<number>();
  const nonces = new Map<number, string>();
  await writeChartTags(context, run, [{ it, i: 0, target: group }], [undefined], taggedOk, nonces);
  return { tagged: taggedOk.has(0), nonce: nonces.get(0) };
};

/**
 * The charts the late stage may group, and what it made of them. See `group-late.ts`.
 *
 * ONLY a chart whose re-read ran every ask and never came back whole (so it did not group), that is loose now, whose config landed
 * and whose anchor holds a draw nonce, and whose shapes' ids are all known. A chart whose own `addGroup` was refused had a whole
 * listing and is not here: asking again would only be refused again.
 */
async function groupLateWhereTheDrawingContextCouldNot(
  run: GroupingRun,
  o: {
    candidates: { it: Grouping; i: number }[];
    tagTargets: (PowerPoint.Shape | undefined)[];
    taggedOk: Set<number>;
    nonces: Map<number, string>;
    wholeMatch: Set<number>;
    grouped: Set<number>;
  },
): Promise<Map<number, LateGrouped>> {
  const charts: LateChart[] = [];
  for (const { it, i } of o.candidates) {
    if (o.wholeMatch.has(i) || o.grouped.has(i) || !o.taggedOk.has(i)) continue;
    const chart = await lateChartOf(it, i, o.nonces.get(i), o.tagTargets[i]);
    if (chart) charts.push(chart);
  }
  return groupLate(charts, writeGroupTags, (index) => {
    run.groupUnanswered = new Set([...(run.groupUnanswered ?? []), index]);
    const [earlier, own] = [run.groupSettle, abandonedSync()];
    run.groupSettle = earlier && own ? Promise.all([earlier, own]).then(() => undefined) : (own ?? earlier);
  });
}

/** A tagged, loose chart as the late stages take it: its nonce, anchor and every shape's id known, on a slide named by id. */
async function lateChartOf(
  it: Grouping,
  i: number,
  nonce: string | undefined,
  tagTarget: PowerPoint.Shape | undefined,
): Promise<LateChart | undefined> {
  if (it.opts.group === false || it.created.length < 2 || !it.opts.tagData) return undefined;
  const anchor = targetRef(tagTarget);
  const ids = it.created.map((sh) => loadedValue(() => sh.id));
  if (!nonce || !anchor) return undefined;
  if (!ids.every((id): id is string => typeof id === "string" && !!id) || ids[0] !== anchor.id) return undefined;
  // The late stages find the slide by its name in contexts of their own, and the host may have renamed it since the grouping sync.
  await it.getSlide.prove?.(slideIds);
  const slideId = slideKeyFor(it.opts, it.getSlide);
  if (slideId === VISIBLE_SLIDE_KEY) return undefined;
  return { index: i, slideId, anchorId: anchor.id, nonce, ids: ids as string[], opts: it.opts };
}

/** How long a run waits for the late answer of a grouping sync that timed out, before it looks for the group it may have made. */
const lateGroupWait = { ms: 3_000 };

/**
 * A grouping sync nobody answered may land after the tags: the chart was treated as ungrouped and its config written on the anchor,
 * then the group formed round them, leaving the config inside a group that no listing of the deck finds as a chart. Once the tags
 * are written, the run waits (bounded) for that sync's late answer and looks whether a group holds the chart's shapes; if so the
 * config and the other tags are written on it. `found` are those charts. A chart whose sync is still unanswered and that has no
 * group yet is `unsure`: it is looked for again when the answer arrives. Only charts whose config landed are looked for.
 */
async function adoptUnansweredGroups(
  run: GroupingRun,
  o: { taggedOk: Set<number>; nonces: Map<number, string> },
): Promise<{ found: Map<number, LateGrouped>; unsure: Set<number> }> {
  const none = { found: new Map<number, LateGrouped>(), unsure: new Set<number>() };
  if (!run.groupUnanswered?.size) return none;
  const charts: LateChart[] = [];
  for (const i of run.groupUnanswered) {
    if (!o.taggedOk.has(i)) continue;
    const chart = await lateChartOf(run.items[i], i, o.nonces.get(i), run.tagTargets[i]);
    if (chart) charts.push(chart);
  }
  if (!charts.length) return none;
  const answered = await settledWithin(run.groupSettle ?? null, lateGroupWait.ms);
  const { found, unsure } = await adoptLateGroups(charts, writeGroupTags);
  const missing = charts.filter((c) => !found.has(c.index));
  // Answered: a chart is in doubt only where a group holds it without its config, or the look got no answer. Not answered: every one.
  const doubtful = answered ? missing.filter((c) => unsure.has(c.index)) : missing;
  if (!doubtful.length) return { found, unsure: new Set() };
  trace(
    "group",
    answered
      ? "a group holds the chart and its config did not land on it: the chart may not be editable"
      : "the grouping sync is still unanswered: the chart may be grouped later and may not be editable",
    { charts: doubtful.length },
  );
  // The answer may come hours later, with nobody waiting: the same look, once, and the same tags if the group is there.
  if (!answered) void run.groupSettle?.then(() => adoptLateGroups(doubtful, writeGroupTags)).catch(() => undefined);
  return { found, unsure: new Set(doubtful.map((c) => c.index)) };
}

/** How long the look after the tags waits for its one sync. */
const LOOK_BUDGET_MS = 10_000;

/**
 * One listing of each loose chart's slide, after its tags are written. Traced, never acted on (see the call at the end of
 * `groupAndTagAll`). It can still carry writes: if the origin-tag loop throws part way, the writes it did queue are left unsynced
 * and this sync sends them.
 */
async function lookAfterTheTags(
  context: PowerPoint.RequestContext,
  refresher: { it: Grouping; i: number }[],
  o: { wholeMatch: Set<number>; grouped: Set<number>; taggedOk: Set<number>; startedAt: number },
): Promise<void> {
  // The charts whose re-read ran every ask, never came back whole, and did not group. One grouped from a subset is not here: its
  // members sit inside the group and off the top-level listing, so `oursListed` could never reach `oursKnown`.
  const unseen = refresher.filter(({ i }) => !o.wholeMatch.has(i) && !o.grouped.has(i));
  if (!unseen.length || !tracing()) return;
  try {
    const collections = unseen.map(({ it }) => it.getSlide().shapes);
    for (const c of collections) c.load("items/id");
    const issuedAt = Date.now();
    await bareSync(context, LOOK_BUDGET_MS, "listing a loose chart's slide again after its tags");
    const syncMs = Date.now() - issuedAt;
    unseen.forEach(({ it, i }, k) => {
      const items = collections[k].items ?? [];
      const listed = new Set(items.map((sh) => loadedValue(() => sh.id)).filter(Boolean));
      const ours = it.created.map((sh) => loadedValue(() => sh.id)).filter((id): id is string => !!id);
      trace("group", "after its tags, the loose chart's slide lists", {
        index: i,
        drew: it.created.length,
        listed: items.length,
        // How many of the chart's shapes this listing names, against how many we have ids for: equal, with the last re-read still
        // stale, says the tag batch cleared it.
        oursListed: ours.filter((id) => listed.has(id)).length,
        oursKnown: ours.length,
        tagged: o.taggedOk.has(i),
        syncMs,
        sinceFirstMs: Date.now() - o.startedAt,
        slide: slideKeyFor(it.opts, it.getSlide),
        ...listingFacts(it.created, items),
      });
    });
  } catch (err) {
    trace("group", "after its tags, the loose chart's slide could not be listed", {
      charts: unseen.length,
      error: errorText(err),
    });
  }
}
