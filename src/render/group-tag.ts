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
   * Re-load the slide's shape collection right before addGroup and re-resolve
   * our shapes out of it BY ID. The Shape proxies returned by earlier syncs'
   * add*() calls have their object paths rewritten to getItem(id) by the time
   * this sync runs, and the web host can't round-trip those ids —
   * addGroup(theseStaleProxies) silently drops the group.
   *
   * THIS IS NOT AN OWNERSHIP CLAIM, and it used to read as one. The doc here
   * promised "the caller can guarantee the target N shapes are the last N on
   * the slide", which described the ORIGINAL positional rule; the matcher has
   * been id-based since, and no call site ever set this field from ownership —
   * all three set it from `spansBatches()`, i.e. "this chart's proxies crossed
   * a sync boundary". Contract and use had diverged, and anyone reaching for a
   * real ownership guarantee would have found this field, read that sentence,
   * and been wrong. The honest reading is the only one the code implements:
   *
   *   set it when the created proxies may be stale — nothing more.
   *
   * There is deliberately no ownership flag to reach for instead. Only the
   * self-test and the demo path add their own blank slides; the pane's Insert
   * and the deck-wide update both draw onto the USER's slides, so a rule gated
   * on ownership would improve the measurement and not the product.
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
  // A slide we JUST drew onto cannot be empty, so an empty answer is the
  // host reading short — the `hollowReads` behaviour, seen for real when
  // one readback asked about 19 shapes and was told 3. Worth its own line
  // because the alternative readings of `refreshed=0` want different
  // fixes, and from a run log they are indistinguishable.
  run.unlisted.delete(i);
  if (!items?.length && it.created.length) {
    // COUNTED AND TRACED ONLY ONCE THE RETRY HAS RUN OUT. An empty first
    // answer that a settled re-read then fills in is not a fault the
    // round should carry — counting it would report the host as failing
    // on a chart that came out fine, and `emptyReReads` is read as a
    // per-round friction number.
    if (!lastAttempt) {
      traceColdReRead("empty", i, it.created, items, readFacts);
      return true;
    }
    hostFriction.emptyReReads += 1;
    trace("group", "the re-read before grouping came back empty", {
      index: i,
      drew: it.created.length,
      // WHICH SYNC OF THIS CONTEXT. See `syncsPerContext`: the deck-wide
      // update runs every chart through one context and the re-read decays
      // chart by chart, so the count is the x-axis that says whether the
      // context is what wears out.
      contextSyncs: syncsOf(context),
      // AND THAT THE PAUSE DID NOT SAVE IT, which is the one thing the
      // line could not say before. An empty read here has now survived a
      // settle delay, so it is not the host still catching up.
      afterRetry: true,
      ...lastAskFacts(readFacts),
    });
    return false;
  }
  // By ID, which is exact and works on any slide. The old rule was "the
  // chart's shapes are the LAST N on the slide" — true of a blank slide
  // this run added, and false of the slide the user is looking at, which
  // is why the ordinary insert path could not use this at all and lost
  // its grouping and its config tag on every chart big enough to need
  // more than one batch.
  const byId = new Map<string, PowerPoint.Shape>();
  // Read through `loadedValue`: a shape whose id no load was answered for THROWS
  // `PropertyNotLoaded` on a host rather than answering undefined, and an
  // unresolved id is exactly the case this join is written to survive.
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
  // A ZERO MATCH IS ALSO WORTH ASKING AGAIN, and it was the one case the
  // retry did not cover. Rounds 066 and 067 both showed five of five
  // single-batch charts declining with `not grouping` and NO settle-delay
  // line beside them: the re-read was not empty, so the empty branch never
  // fired, and nothing matched, so the partial branch never fired either.
  // It fell straight through to `use: "none"`.
  //
  // The likely cause is the settling the retry already fixes for charts 4
  // and 5. A single-batch chart loads its shape ids in the very sync that
  // creates them and re-reads on the next one, so either side of the join
  // can still be unresolved — `created[k].id` undefined, or the collection
  // listing shapes under ids it has not settled on yet.
  //
  // Cheaper than it looks: the pause is spent only on a chart that was
  // about to be declined anyway, and if the second look matches nothing
  // either then everything below behaves exactly as it did before.
  if (!matched.length && !lastAttempt) {
    traceColdReRead("zero-match", i, it.created, items, readFacts);
    return true;
  }
  if (matched.length === it.created.length) {
    // Same order as `created`, so index 0 stays the chart's anchor and
    // `ungroupedFallback`'s "everything after it is a part" holds.
    freshMembers.set(i, matched as PowerPoint.Shape[]);
    wholeMatch.add(i);
    if (attempt > 0) traceWholeOnRetry(i, it.created.length, readFacts);
  } else if (matched.length) {
    // ASK AGAIN FIRST. A partial match is the OTHER shape of the same
    // fault the empty read is — chart 4 of 8 matched 20 of its 24 shapes
    // in every round for five rounds running, which is a read that has not
    // finished rather than four shapes that are missing. Only once a
    // settled re-read has said the same thing twice is the trade below a
    // real trade.
    if (!lastAttempt) {
      traceColdReRead("short", i, it.created, items, readFacts, matched.length);
      return true;
    }
    // A PARTIAL match is GROUPED — the owner's call, taken 2026-08-19,
    // and it reverses what this branch did for the eight days before it.
    //
    // The two harms, both real, neither free:
    //
    //     group the subset   the chart is re-editable; the shapes the host
    //                        withheld stay loose inside its own box
    //     group nothing      the chart is whole, and loses its config about
    //                        two times in three
    //
    // The second number is what decided it. Measured 2026-08-15 over the
    // whole round archive, joining each chart's grouping outcome to its
    // tag:
    //
    //     grouped      64 chart(s),  1 lost the tag =  2%
    //     NOT grouped  62 chart(s), 41 lost the tag = 66%
    //
    // A group is a handle made in the grouping batch and never resolved,
    // so the config tag lands on it. Without one the tag falls back to a
    // `created` handle and this host refuses it. So declining to group is
    // not the free, conservative choice it used to read as here — it is
    // the choice that costs the chart its config most of the time, and a
    // chart that has lost its config is not a chart any more, it is
    // twenty-four shapes.
    //
    // WHAT IT COSTS, stated so nobody rediscovers it from a deck.
    // `4feb5be` left this on a real slide — `grouped the chart's shapes
    // charts=1 partial=1 left=0:4`, with `label-1-3`, `baseline`,
    // `series-label-0` and `series-label-1` loose beside the group. Drag
    // the chart and those four stay where they were. They are inside the
    // chart's box, so they look like part of it, and nothing warns the
    // user. That is the price, it is paid on this host only, and it is
    // paid in exchange for the chart still being editable at all.
    //
    // THE REMAINDER IS NOT WRITTEN DOWN FOR THE NEXT UPDATE TO DELETE,
    // and that was considered first. The parts tag would carry the
    // stranded ids and the redraw would take them with the group, which
    // sounds strictly better and is not: the only ids we hold for those
    // shapes are the ones CREATION returned, and the ids creation returns
    // are precisely the ones this host has been observed not to answer to
    // (`withOwnId 7 of 7 … matched 0`, rounds 068/069 — the host lists a
    // freshly drawn slide's shapes under ids it never handed us). Writing
    // an unconfirmed id into a list the update path DELETES BY is how a
    // cleanup becomes a data loss. A shape the host would not name is not
    // a shape we may delete; that rule is older than this branch.
    //
    // Deliberately NOT falling through to the positional rule below. That
    // branch is safe only when NOTHING matched by id, because a slide
    // holding the user's own shapes can satisfy `items.length >=
    // created.length` while the chart itself read short — and "the last
    // N" would then reach past the chart into the user's content and
    // group it in, to be deleted with the chart on the next update.
    //
    // ONE BOUND ON IT, and it is not in the call as the owner stated it —
    // he weighed 20 of 24, which is what every round on record produces.
    // The group has to be MOST of the chart. A group holding one shape
    // while twenty-three sit loose around it is not a chart the user can
    // drag; it saves the config and destroys the object, which is not
    // the trade that was taken. Strict majority rather than a tuned
    // share, because "more of the chart is inside the group than outside
    // it" is a statement about the object, and any other number would be
    // one somebody invented. Below it, the old behaviour exactly.
    const majority = matched.length * 2 > it.created.length;
    // NOT added to `wholeMatch`: this list is a subset, so the parts tag
    // and the single-member tag swap must go on using `created`.
    if (majority) freshMembers.set(i, matched as PowerPoint.Shape[]);
    hostFriction.shortReReads += 1;
    trace("group", "the re-read matched only some of the chart's shapes", {
      index: i,
      drew: it.created.length,
      matched: matched.length,
      // AND WHAT WAS DONE ABOUT IT. The same line meant "so the chart was
      // not grouped" until 2026-08-19 and means "so the chart was grouped
      // without them" now, and a round archive spans both. A reader
      // joining this to `grouped the chart's shapes` should not have to
      // date the build to know which — nor to work out which side of the
      // majority bound a chart fell.
      grouping: majority ? "the subset the host named" : "nothing — the host named too little of the chart",
      // See the empty-re-read line above: the sync count is what turns a
      // decay curve into a measurement.
      contextSyncs: syncsOf(context),
      // Survived a settle delay, so this is not the host still catching up.
      afterRetry: true,
      ...lastAskFacts(readFacts),
    });
  } else if (!matched.length) {
    // SAID OUT LOUD, because a zero match has been invisible. The only
    // line it produced was `not grouping … refreshed: 0`, which reads
    // identically to an empty re-read — and the two want different fixes,
    // one being a host that lists nothing and the other a host that lists
    // shapes under ids we cannot join to. Rounds 066/067 could only be
    // told apart by hand, from the ABSENCE of a settle-delay line.
    hostFriction.unmatchedReReads += 1;
    trace("group", "the re-read named none of the chart's shapes", {
      index: i,
      drew: it.created.length,
      listed: items.length,
      // How many of OUR shapes could even offer an id to match on. If this
      // is 0 the join failed on our side, not the host's, and the fix is a
      // different one.
      withOwnId: it.created.filter((sh) => loadedValue(() => sh.id)).length,
      contextSyncs: syncsOf(context),
      afterRetry: true,
      // WHAT IT LISTED INSTEAD, and how fast. See `listedIdsForTrace`
      // and `readFacts`: the line said "listed 3" and not which 3.
      ...lastAskFacts(readFacts),
      ...listingFacts(it.created, items),
    });
    // The positional rule below is deliberately still reachable: it is
    // the honest last resort for a host that will not read ids back, and
    // it is the branch that only fires when NOTHING matched.
    if (items.length >= it.created.length) {
      const chose = items.slice(items.length - it.created.length);
      // WHICH SHAPES THE GUESS ACTUALLY PICKED, because the guess has
      // been observed picking ANOTHER CHART'S and nothing could say so.
      //
      // 29 archived `addGroup` throws (rounds 068-175) are all preceded
      // by this branch, and their `fullStatements` show the seven ids it
      // handed over resolving to seven null objects. Reconstructed
      // against the deck, those ids are the PREVIOUS chart's shapes —
      // already absorbed into that chart's group, so no longer top-level.
      // The listing was one grouping-event stale and its tail named the
      // wrong chart.
      //
      // When the stale tail happens to name shapes that are still LOOSE,
      // the same guess SUCCEEDS — on the wrong chart's shapes — and
      // `wholeMatch` then feeds them to the parts tag as this chart's
      // own. That case throws nothing and traces nothing, so the archive
      // cannot distinguish it from a correct group. This line is what
      // makes the next round able to.
      //
      // `mine`/`chose` rather than a verdict: the ids are the evidence,
      // and a instrument that decides for the reader is how a wrong
      // conclusion outlives the thing that produced it.
      const mine = it.created.map((sh) => loadedValue(() => sh.id) ?? null);
      const chosenIds = chose.map((sh) => loadedValue(() => sh.id) ?? null);
      trace("group", "the positional guess picked the tail of the listing", {
        index: i,
        mine,
        chose: chosenIds,
        listed: items.length,
      });
      // WE KNOW OUR OWN IDS HERE, AND THE GUESS PICKED NONE OF THEM.
      //
      // Round 179, the first round after this line was added, verbatim:
      //   mine  ["35","36","37","38","39","40","41"]
      //   chose ["27","28","29","30","31","32","33"]
      // Zero overlap. Not a near miss — a different chart's seven
      // shapes, taken because the host's listing was one grouping-event
      // stale and its tail named the chart before this one.
      //
      // That round threw, because 27-33 had already been absorbed into
      // their own group and every `getItemOrNullObject` came back a null
      // object. **The same guess on shapes that are still LOOSE would
      // SUCCEED**, grouping another chart's shapes under this chart's
      // name and writing them into its parts tag — silently, with
      // nothing thrown and nothing traced. That is the outcome this
      // guard exists to prevent, and it is a guess away from the 29
      // archived throws.
      //
      // REFUSING IS STRICTLY BETTER THAN GUESSING WRONG. An ungrouped
      // chart keeps its own shapes and loses its group; a wrongly
      // grouped one takes another chart apart and claims its shapes.
      // The first is a known, measured, recoverable state this project
      // has instrumented for months. The second corrupts two charts and
      // reports success.
      //
      // Narrow on purpose: this only fires when we HAVE our ids and none
      // of them is in the tail. The branch below — no ids to match on at
      // all — is untouched, because there the positional rule is the
      // honest last resort it was written to be.
      if (!positionalGuessNamesOurs(mine, chosenIds)) {
        trace("group", "not grouping: the positional guess named no shape of ours", {
          index: i,
          mine,
          chose: chosenIds,
          listed: items.length,
        });
      } else {
        freshMembers.set(i, chose);
        // A GUESS IS NOT A MATCH, AND IS NEVER WRITTEN DOWN AS THE CHART'S
        // PARTS: not in `wholeMatch`. That set feeds the parts tag, and from
        // there the owner tags and the next Update's deletes. With no id of
        // ours to check it against the tail of the listing is whatever was
        // drawn last: on a slide where one batch drew two charts it is the
        // SECOND chart's shapes for both, so both listed them and the next
        // Update of either deleted the other's chart. The parts tag falls back
        // to the shapes this chart drew (`created`). The guess may still be
        // grouped; if it is wrong that leaves strays, which a list could not.
        //
        // (Since 2026-12-19. This used to be `wholeMatch.add(i)`, on the
        // reasoning that the guess is `created.length` long.)
      }
    }
  } else if (items.length >= it.created.length) {
    // No ids to match on at all — a host that would not read them back.
    // The positional rule is still right for a slide this run added
    // blank, which is every slide the demo path draws on.
    // A guess, so not `wholeMatch`: see the positional branch above.
    freshMembers.set(i, items.slice(items.length - it.created.length));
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
    // Inside the try, all of it. Resolving the collections and queueing their
    // loads can throw SYNCHRONOUSLY — `getSlide()` reaches into the host, and
    // a host that hands back something without a `.load` (seen on the web as
    // "e.load is not a function") took down the whole PowerPoint.run from out
    // here. That failed the entire update of a chart whose shapes had already
    // committed: Same Scale across the deck reported one thrown TypeError for
    // work that was, on the slide, done. Everything this block does is a
    // best-effort refresh — the catch below already says so — so it all
    // belongs where the catch can reach it.
    // ASKED TWICE, and the second time after a pause. See `REREAD_RETRY_MS`:
    // this host does not populate a freshly materialised slide's shape
    // collection straight away, and a chart drawn onto a slide this run just
    // added WAS grouped 1% of the time against 99% on a slide that already had
    // shapes.
    //
    // **THAT 1% IS HISTORY — it is 36 of 36 as of 2026-08-25**, and this retry
    // is why. The figure is kept because it is the reason the code exists, not
    // because it describes the host today; `docs/WHAT-WE-KNOW.md` carries the
    // current rate and `scripts/claims.mjs` checks it every round. The same
    // stale figure was still being quoted as current in `BACKLOG.md` twenty
    // rounds after it stopped being true, because nothing could tell.
    //
    // `pending` carries the charts whose answer was short or empty;
    // anything that matched is out of the loop after the first pass and pays
    // nothing.
    //
    // A FRESH slide handle per attempt, from `it.getSlide()` — not the
    // collection from last time. Office.js will have rewritten the previous
    // attempt's slide path to `slides.getItem(id)` by now, and this host
    // refuses shapes hanging off that; the draw loop takes a fresh proxy per
    // batch for the same reason (see SlideThunk).
    let pending = refresher;
    for (let attempt = 0; pending.length && attempt <= REREAD_ATTEMPTS; attempt++) {
      const lastAttempt = attempt === REREAD_ATTEMPTS;
      if (attempt > 0) {
        const slides = countBy(pending.map(({ it }) => slideKeyFor(it.opts, it.getSlide)));
        await pauseBeforeReRead(attempt, pending.length, slides);
      }
      const collections = pending.map(({ it }) => it.getSlide().shapes);
      const retry: typeof pending = [];
      // `items/id`, named, since #309 (3710c3f, 2026-08-07). Microsoft's own
      // guidance is that a bare `load("items")` loads the collection and not
      // its items' properties, and `id` is the one property this block reads.
      //
      // A comment here said the opposite until 2026-12-15: that this was the one
      // bare `items` load in the file, changed to `items/id` and changed BACK.
      // It described a revert that #309 itself undid the same day, and it sat
      // above a line that contradicted it for four months. The suite pins the
      // current rule: `never loads a bare items`.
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
      // WHAT THE PAUSE BOUGHT, counted in production. Everything that came
      // into this attempt and is not going round again resolved on it — so on
      // a retry attempt that is exactly the set of charts a settled re-read
      // repaired. It is the only number that can say whether the tracker's
      // settling-slide theory holds on the real host; the fake can only say
      // that the code does what it was written to do.
      //
      // COUNTED BY OUTCOME, NOT BY ABSENCE FROM `retry`, since 2026-12-15. On
      // the last attempt nothing goes round again, so "not in retry" was every
      // chart, and a chart whose re-read named none of its shapes was booked as
      // repaired. Round 541's skip read `unmatchedReReads 1, reReadsRepaired 1`
      // for one chart that failed. A chart is repaired when its re-read came back
      // whole; a majority subset is grouped but is not that.
      if (attempt > 0) hostFriction.reReadsRepaired += pending.filter(({ i }) => wholeMatch.has(i)).length;
      pending = retry;
    }
    return false;
  } catch (err) {
    // Say so. This catch was silent, and silence here is the mistake this
    // project has now paid for twice: `refreshed=0` in a run log means
    // "freshMembers was never set", and a refresh that THREW and a refresh
    // that matched nothing produce exactly the same zero. They want different
    // fixes — one is a host refusing a read, the other is a match rule that
    // does not fit the slide — and no deck can tell them apart. Same lesson as
    // the settle's "never asked" versus "asked and failed".
    trace("group", "the re-read before grouping faulted", {
      charts: refresher.length,
      error: errorText(err),
    });
    return true;
  }
}

/**
 * Queue one chart's `addGroup`, or undefined when the host throws at it.
 *
 * ITS OWN TRY, because the loop that calls it shares one with the sync that
 * commits every chart's group. A synchronous throw for the SECOND chart then
 * unwound the loop after the first chart's `addGroup` was already queued: the
 * first chart was grouped on the slide and reported ungrouped, so its config tag
 * went onto a member and the parts-tag fallback ran for a chart that had a group
 * to carry both. A chart whose own call throws is left ungrouped, as the
 * "no member handle" branch leaves one, and the others carry on.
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
    for (const { it, i } of groupable) {
      // Members RE-RESOLVED in this batch, off a slide handle taken in this
      // batch — never the proxies the re-read handed back a sync ago.
      //
      // A shape proxy carries its parent's object path. `freshMembers` came
      // out of `collections[k].items`, whose parent is the slide handle the
      // re-read sync resolved — so by now Office.js has rewritten that path to
      // `slides.getItem(id)`, and every member's path with it. A real host
      // named this exactly, listing the statements it refused:
      //
      //   var itemOrNullObject = slides.getItemOrNullObject(...);   ← fresh
      //   var slide = slides.getItem(...);                          ← the re-read's, rewritten
      //   var shapes1 = slide.shapes;
      //   var shape = shapes1.getItem(...);                         ← refused, 5010
      //
      // Both handles are in the same batch, and it is the rewritten one the
      // members hang off that fails. The members were never too old; their
      // PARENT was. Re-resolving by id costs nothing — the ids came from a
      // re-read one sync ago, so the shapes are there — and it is the same
      // access `settleAndTagChart` uses on the path that carries real charts.
      const refreshed = freshMembers.get(i);
      const choice = chooseGroupMembers({
        refreshedIds: refreshed?.map((s) => loadedValue(() => s.id)),
        askedForRefresh: !!it.refreshShapes,
      });
      // Nothing safe to group with. Leave the chart loose and let the tag
      // path have its turn — an ungrouped chart that carries its config is
      // re-editable; a grouped one that lost its config is not, and grouping
      // through a refused handle costs BOTH: `addGroup` throws, and the throw
      // takes the batch's tagging with it.
      if (choice.use === "none") {
        trace("group", "not grouping: no member handle this host will accept", {
          index: i,
          refreshed: refreshed?.length ?? 0,
          // WHICH SLIDE, because a lead is sitting in the archive that cannot
          // be tested without it. Rounds 043-045 each lost a chart's config,
          // and the one line that names a slide named `257#0` every time — an
          // id whose second half is `0`, which is not the shape this host
          // gives a slide it has finished adding. Two such ids appear among
          // every round's added slides.
          //
          // So the question is whether the charts that lose their tag are the
          // ones sitting on those slides, and today it can only be inferred
          // from a single settle-pass line. Putting the slide on the three
          // lines that decide a chart's fate — no group, tag refused, tag
          // never queued — makes it a join instead of a guess, and costs a
          // string already in hand.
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
      // Accessible alt text on the group, queued in this same grouping sync so
      // a screen reader announces the chart — the description the engine built.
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
    // AFTER the sync, so the name is an outcome the line knows — the mistake
    // `batch committed` made, and the reason there is no commit line here
    // either. Written unconditionally whenever anything grouped.
    //
    // This is the fifth failure-only field this repo has built. Grouping spoke
    // only when it refused, so the 2026-08-11 round left a slide carrying one
    // `PowerChart` group PLUS four loose shapes — `label-1-3`, `baseline`,
    // `series-label-0`, `series-label-1`, all inside the chart's own box, all
    // with lower ids than the group — and the log could not say whether the
    // group took a subset or four shapes from an earlier draw survived it.
    // It said so on its very next outing (`partial=1 left=0:4`), which is
    // what got the partial match thrown away — for eight days, until the owner
    // weighed it against the 66% of ungrouped charts that lose their config
    // and called it the other way on 2026-08-19.
    //
    // So `partial` is an OUTCOME again, and it is the only line that reports
    // the cost of that call: `left=0:4` says chart 0 has four shapes loose
    // inside its own box. It was briefly an invariant expected to read 0
    // forever, and the field is unchanged either way — which is the argument
    // for having kept it. A round archive spans both meanings; the matcher's
    // `grouping:` field on the short-read line is what dates a round.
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
    // RE-RESOLVED by id off a slide handle taken now, which is the same trick
    // the grouping loop above uses and the one this recovery forgot.
    //
    // It used to hand back `freshMembers[0]`, and that is the proxy whose
    // PARENT was rewritten to `slides.getItem(id)` — the exact handle whose
    // refusal just failed the grouping. So the recovery reached for the one
    // thing guaranteed to fail again, and a real host said so twice in the
    // same breath: `InvalidParam passed to GetItem(id)` on the group, then
    // `Cannot read properties of undefined (reading 'add')` on the tag.
    // Five charts in one run lost their config that way.
    //
    // Only the id crosses; the handle never does. Where the id cannot be read
    // there is nothing better to offer than the proxy itself, and the settle
    // pass gets the last word either way.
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
      // Per chart, because one bad target used to cost every chart after it.
      //
      // A real host answered `target.tags` as UNDEFINED here — "Cannot read
      // properties of undefined (reading 'add')", four times in one run,
      // each time on a chart whose grouping had just been refused with
      // InvalidParam 5010. That throw is SYNCHRONOUS, so it escaped the loop
      // and took the whole batch's tagging with it: the charts after it lost
      // their config without ever being attempted. `updateChartsInSlides`
      // was made per-chart resilient for exactly this shape of failure; this
      // loop never was.
      let configQueued = false;
      try {
        // BEFORE the tag write, in this same batch, while `target` is still the
        // live proxy that drew the shape. A binding taken here is the one
        // handle the settle can use later that is neither an id nor a
        // collection read — see `bindTagTarget`. It is best-effort: if it
        // fails the tag write below is unaffected.
        // The nonce first, so the binding's id can say which chart it is (`anchor-binding.ts`): the chart finds it again from its own
        // slide and nonce after a reopen, and a redraw deletes it with the anchor it replaces. No sync is added.
        const nonce = newDrawNonce();
        const slide = slideKeyFor(it.opts, it.getSlide);
        const derived = slide === VISIBLE_SLIDE_KEY ? undefined : drawBindingId(slide, nonce);
        bindingIds[i] = derived ?? mintBindingId();
        if (!bindTagTarget(context, target!, bindingIds[i]!)) bindingIds[i] = undefined;
        target!.tags.add(CHART_TAG, it.opts.tagData!);
        configQueued = true;
        // The rest of an ungrouped chart travels with the tagged shape, so an
        // in-place update can delete all of it — see CHART_PARTS_TAG.
        if (partsJson[i]) target!.tags.add(CHART_PARTS_TAG, partsJson[i]!);
        addDrawNonce(target!, i, pending, nonce);
        // What this chart was drawn from, so its next update can tell a scene
        // it can diff from one it only thinks it can. See CHART_SCENE_TAG.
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
    // The config tag is on the slide from here. The origin tag below is a
    // separate sync and a separate risk — losing it costs drag tracking,
    // not re-editability — so `tagged` is decided at THIS line, not after.
    for (const { i } of queued) {
      taggedOk.add(i);
      const drawn = pending.get(i);
      if (drawn) nonces.set(i, drawn);
    }
    // WHICH ROUTE WORKED, because only the failures were ever recorded and a
    // rate needs both halves.
    //
    // `tagging failed` carries `from`, and pooled over the archive it reads
    // created 235, undefined 61, group 51, by-id 26 — which looks damning for
    // the creation proxy and says nothing, because nothing counted the
    // SUCCESSES per route. A route chosen ten times as often will fail ten
    // times as often at the same rate.
    //
    // It is not academic: the probe sheet answers
    // `tag-the-creation-proxy-a-sync-later => yes` 148 of 148, so on that
    // evidence alone the creation proxy is the route to prefer — and the
    // failure counts alone say the opposite. Neither is a rate. This line is
    // the missing denominator, and until a round carries it, no comparison
    // between these routes is worth making.
    {
      const per: Record<string, number> = {};
      for (const { i } of queued) per[String(targetFrom[i])] = (per[String(targetFrom[i])] ?? 0) + 1;
      trace("group", "config tags written, by target route", { charts: queued.length, from: per });
    }

    // The frame origin the chart was drawn at, AND the position its tagged
    // shape ended up at ("anchor"). Both are needed, and the anchor is only
    // knowable once the sync above has resolved the shape — hence a second
    // round-trip, batched across every chart in the run.
    //
    // Why both: an update must land the chart where the user LAST LEFT IT.
    // Re-rendering at the tagged shape's corner drifts (that corner is a
    // bounding box, not the frame origin), but re-rendering at the recorded
    // origin teleports a chart the user has since dragged back to where it was
    // first inserted. Storing the anchor lets the update shift the origin by
    // exactly how far the shape has moved since — stable when untouched,
    // faithful when moved.
    //
    // ITS OWN try, because losing it is not what the catch below describes.
    // The config tag committed one sync ago and `taggedOk` already says so:
    // these charts ARE re-editable, and reporting "not re-editable until
    // repaired" over a failed origin write is a false alarm that sends a
    // reader looking for lost configs there are none of.
    //
    // The two writes are separate syncs, so either can fail without the other
    // — and this is the pair that fails asymmetrically, because the config tag
    // commits FIRST. A host that starts refusing mid-pass therefore produces
    // config-lands-origin-fails as its good case, and the old shared catch
    // reported it as "charts are not re-editable until repaired". That is the
    // lie worth spending a try/catch to avoid: it is false, and it is the
    // outcome a degrading host reaches most often.
    //
    // Arrived alongside the `tagAnchorIndex` experiment, which has since been
    // reverted for want of any measured effect. This did not go with it: it
    // describes the order of two writes, which the anchor never touched.
    //
    // THROUGH THE BINDING WHERE THERE IS ONE, because this write is the one
    // that cannot avoid a resolved handle. The config tag is queued BEFORE the
    // `load("id,left,top")` and lands; the origin tag needs the loaded
    // position, so it is written after that load has resolved `target` into
    // `shapes.getItem(id)` — which is exactly the handle this host refuses.
    //
    // That is not a theory about the mechanism, it is where the failures went.
    // Before the binding change the CONFIG tag took the 5010s and the origin
    // tag none; after it the config tag takes none and the origin tag takes
    // eight or nine a round, on roughly half the charts drawn (rounds 073/074:
    // 9 of 19 and 8 of 17). The refusal did not go away, it moved to the only
    // write still going through a resolved proxy.
    //
    // A binding is taken from the LIVE proxy in the batch that drew the shape
    // and resolved by a key we chose, so it goes through neither an id nor a
    // collection read. `bindTagTarget` already takes one on every chart and
    // nothing has used it — `settledByBinding` is 0 across five rounds,
    // because the settle only runs when the config tag fails and it stopped
    // failing. This is the write that needs it.
    //
    // Falls back to `target` when there is no binding (below 1.8, or the host
    // refused it), which is exactly today's behaviour — so the worst case is
    // what is already happening.
    try {
      for (const { it, target, i } of queued) {
        const bid = bindingIds[i];
        const via = bid ? bindingShape(context, bid) : undefined;
        (via ?? target)!.tags.add(
          CHART_ORIGIN_TAG,
          // The POSITION still comes from the loaded target — it is the one
          // thing only the host can say, and reading it is not what the host
          // refuses. Only the WRITE moves to the unresolved handle.
          JSON.stringify([it.opts.left ?? 60, it.opts.top ?? 90, target!.left, target!.top]),
        );
      }
      await boundedSync(context, "writing the chart's origin tag");
    } catch (err) {
      // Named for what it costs: an update re-renders at the recorded origin
      // and cannot shift it by how far the user has dragged the chart since.
      // The chart is re-editable; it may just walk if it has been moved.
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
    // The charts are on the slide but carry no config, so they are not
    // re-editable — and this used to be entirely silent, which is why a real
    // run shipped 19 untagged charts with nothing in the log to say when or
    // why. No retry here on purpose: a retry against a host that just
    // dropped a sync is how this project got its duplicate slides. The
    // settled repair pass re-reads the deck and plans a `retag`, which is
    // the same job done with evidence.
    trace("group", "tagging failed — charts are not re-editable until repaired", {
      charts: queued.length || taggable.length,
      // See `targetFrom`. Without this the trace says a write failed and not
      // which of four handles it went through, and the two resolved ones are
      // the whole question.
      from: countBy((queued.length ? queued : taggable).map((t) => targetFrom[t.i])),
      // The slides this batch was writing to, deduplicated — the batch covers
      // several charts, so one id would be a guess about which. Same purpose
      // as on the `not grouping` line above: it turns the `NNN#0` lead into a
      // join rather than an inference off a single settle-pass line.
      slides: [...new Set((queued.length ? queued : taggable).map((t) => slideKeyFor(t.it.opts, t.it.getSlide)))].join(
        ",",
      ),
      error: errorText(err),
    });
  }
}

/**
 * Group the inserted shapes and persist the config tag for ANY number of charts
 * — grouping in one sync, tagging in a second, however many charts there are.
 *
 * Two properties, and the ORDER of these syncs is what buys them:
 * - A host that lacks grouping (e.g. PowerPoint on the web) or tags must never
 *   roll back the already-committed shapes. So the shapes must already be
 *   committed (a prior context.sync) before this runs, and group/tag get their
 *   own syncs after.
 * - Round-trips must not scale with the chart count. Each sync is a trip to
 *   PowerPoint; a per-chart sync is what made Same Scale 4N of them.
 *
 * The cost of batching is granularity: one chart's addGroup throwing now leaves
 * every chart in the batch ungrouped rather than just its own. That is the same
 * outcome the per-chart catch already produced, just wider — and in both cases
 * the charts are on the slide, because their shapes committed a phase earlier.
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
   * WHERE each tag target came from, which is the one thing the failure trace
   * could never say.
   *
   * Six rounds lost half a deck of config tags to `InvalidParam passed to
   * GetItem(id)` here, and every one of them recorded the error and the count
   * and nothing about the handle it was written through. That is the difference
   * between the four routes below, and it decides the fix:
   *
   *   created    the proxy that drew the shape, never loaded — the host takes
   *              writes through this one however old it is
   *              (`tag-the-creation-proxy-a-sync-later: yes`, four rounds)
   *   refreshed  the pre-grouping re-read, which a `load()` has RESOLVED, and
   *              which Office.js has therefore rewritten to `shapes.getItem(id)`
   *   group      the group made in the grouping batch, also never loaded
   *   by-id      an explicit `getItemOrNullObject(id)` lookup
   *
   * `refreshed` and `by-id` are the resolved pair and are what this host
   * refuses; `created` and `group` are not. A round that says which was used
   * turns "the tag write failed" into "the tag write failed THROUGH A RESOLVED
   * HANDLE", which is a fix rather than another investigation.
   */
  const targetFrom = items.map(() => "created");
  // Which charts actually ended up as one shape. The rest hang everything the
  // group would have carried off their first shape instead — see below.
  const grouped = new Set<number>();
  // Grouping is PowerPointApi 1.8+; skip entirely where unsupported.
  const groupable = items
    .map((it, i) => ({ it, i }))
    .filter(({ it }) => it.opts.group !== false && it.created.length > 1);
  // Re-load shape collections for items that asked to refresh — one sync for
  // all of them, then re-resolve our own shapes out of each collection BY ID.
  // See Grouping.refreshShapes: bypasses the stale-proxy trap the web host
  // trips on.
  //
  // NOT just the groupable ones. A degraded picture is a single shape, so it is
  // not groupable, and it went to the tag step holding the proxy it was created
  // with. The web host then rejected that proxy outright:
  //
  //   InvalidParam passed to GetItem(id) | code=5010
  //   errorLocation: ShapeCollection.getItem
  //   statement: var shape = shapes.getItem(...); var tags = shape.tags;
  //
  // Twenty-eight times in one 38-item run, which is where that run's missing
  // tags went. The stale-proxy trap is not a property of GROUPING; it is a
  // property of using a proxy across a sync boundary, and tagging does that
  // too.
  // Every item that ASKED to refresh, not just the groupable ones — but only
  // those that asked, because a re-read costs a round trip and this host answers
  // it short or empty often enough that asking for one a chart does not need is
  // a way to LOSE a group, not gain one (see the `needsRefresh` call site).
  //
  // This filter used to be justified by "the last N shapes on the slide is only
  // true of a slide this run added blank" — the positional rule, gone since the
  // matcher went id-based below. Matching by id is safe on any slide, so what
  // remains is a cost argument, not a correctness one.
  const refresher = items.map((it, i) => ({ it, i })).filter(({ it }) => it.refreshShapes);
  const freshMembers = new Map<number, PowerPoint.Shape[]>();
  /**
   * The charts whose member list is the WHOLE chart, as against a subset the
   * host named while withholding the rest.
   *
   * Needed because `freshMembers` now carries both. Grouping wants either — a
   * subset is still provably ours and still worth a group (see the partial
   * branch below) — but two other readers want only the whole list:
   *
   * - `ungroupedFallback` builds the parts tag off it, and a short parts tag on
   *   a chart that ends up ungrouped is worse than none: the next update deletes
   *   the anchor and the parts it names and redraws everything, leaving the
   *   shapes nobody wrote down behind. That case is reachable — grouping can
   *   still throw after a subset was chosen — so it is not theoretical.
   * - the single-member tag-target swap below assumes `fresh[0]` is the chart's
   *   anchor, which is true of a one-shape chart and false of a one-shape SUBSET
   *   of a twenty-four-shape chart.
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

  // A refreshed single shape is the tag target from here — the whole point of
  // refreshing it. Grouped items get their target replaced by the group below.
  //
  // WHOLE MATCHES ONLY. `fresh[0]` is the chart's anchor when the list is the
  // chart; when it is a subset the host named, a one-member list would mean the
  // host named ONE shape of a chart that may have twenty-four — whichever one it
  // felt like naming, not the anchor. Tagging it would put the config on a bar.
  //
  // UNREACHABLE while the majority bound above stands, and said out loud rather
  // than left to look like a live path: a one-member subset can only be a
  // majority of a one-member chart, which is a whole match. This guards the
  // bound moving, not a case that happens today.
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
  // Whatever the tagging sync did not resolve, ask for once more, on its own.
  //
  // Only the taggable items got `load("id,left,top")` above, and only if that
  // sync landed. Everything else — an untagged chart, a host below 1.3, and
  // every chart in a run whose tagging threw — reaches here holding a proxy
  // that has never been loaded. That is not a reason to lose the target: the
  // shapes are on the slide and the caller wants to know where. One extra
  // round-trip, paid only when something is actually missing, and best-effort
  // like everything else after the shapes commit.
  const unresolved = items.map((_, i) => i).filter((i) => tagTargets[i] && !targetRef(tagTargets[i]));
  if (unresolved.length) {
    try {
      for (const i of unresolved) tagTargets[i]!.load("id,left,top");
      await boundedSync(context, "reading back where the charts landed");
    } catch {
      /* the host would not say where they are — the caller keeps its old target */
    }
  }
  // AFTER THE TAGS, ONE MORE LOOK, AND IT CHANGES NOTHING.
  //
  // A chart whose re-read never came back whole, and that did not group, is
  // left loose. In every such case on record the tag batch that follows then
  // reaches its anchor by id. So
  // either the view cleared with time, or something in the tag batch (it opens
  // with `bindings.add`) cleared it. The fourth ask tests time. This listing,
  // taken after the tag batch, tests the batch: if the fourth ask is still stale
  // and this one lists the chart, the batch is what did it, and grouping after
  // the tags is the fix to try next.
  //
  // OBSERVATION ONLY. It groups nothing, tags nothing and returns nothing: the
  // outcome above is already final. Last in the run, so no write of ours comes
  // after it in this context. Not after a re-read that FAULTED: that chart was
  // never shown stale, so a listing that names it would read as the tag batch
  // clearing a view nobody saw.
  //
  // ONLY WHILE TRACING, which is every round and never a user. Its one possible
  // cost is a sync the host is slow to answer, on a chart that is already loose,
  // and a user gains nothing from the answer. A round reads it.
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
  await lookAfterTheTags(context, reReadFaulted ? [] : refresher, { wholeMatch, grouped, taggedOk, startedAt });
  return items.map((_, i) => ({
    // Resolved to plain values HERE, inside the context that can still read
    // them. A caller handed the proxy would read it after this run is gone.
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
    const chart = lateChartOf(it, i, o.nonces.get(i), o.tagTargets[i]);
    if (chart) charts.push(chart);
  }
  return groupLate(charts, writeGroupTags, (index) => {
    run.groupUnanswered = new Set([...(run.groupUnanswered ?? []), index]);
    const [earlier, own] = [run.groupSettle, abandonedSync()];
    run.groupSettle = earlier && own ? Promise.all([earlier, own]).then(() => undefined) : (own ?? earlier);
  });
}

/** A tagged, loose chart as the late stages take it: its nonce, anchor and every shape's id known, on a slide named by id. */
function lateChartOf(
  it: Grouping,
  i: number,
  nonce: string | undefined,
  tagTarget: PowerPoint.Shape | undefined,
): LateChart | undefined {
  if (it.opts.group === false || it.created.length < 2 || !it.opts.tagData) return undefined;
  const anchor = targetRef(tagTarget);
  const slideId = slideKeyFor(it.opts, it.getSlide);
  const ids = it.created.map((sh) => loadedValue(() => sh.id));
  if (!nonce || !anchor || slideId === VISIBLE_SLIDE_KEY) return undefined;
  if (!ids.every((id): id is string => typeof id === "string" && !!id) || ids[0] !== anchor.id) return undefined;
  return { index: i, slideId, anchorId: anchor.id, nonce, ids: ids as string[], opts: it.opts };
}

/** How long a run waits for the late answer of a grouping sync that timed out, before it looks for the group it may have made (a test shortens it). */
export const lateGroupWait = { ms: 3_000 };

/**
 * A GROUPING SYNC NOBODY ANSWERED MAY LAND AFTER THE TAGS: the chart was treated as ungrouped and its config written on the anchor,
 * and then the group formed round them, so the anchor with the only config sat inside a group that carries nothing and no listing of
 * the deck finds a chart. Once the tags are written, the run waits (bounded) for that sync's late answer and looks whether a group
 * holds the chart's shapes; if so the config and the other tags are written on it, as for any grouped chart. `found` are those charts.
 * A chart whose sync is STILL unanswered and that has no group yet is `unsure`: it is looked for again when the answer arrives, and
 * the answer says it may not be editable. Only charts whose config landed are looked for, and only on the cost of a timeout.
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
    const chart = lateChartOf(run.items[i], i, o.nonces.get(i), run.tagTargets[i]);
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
 * One listing of each loose chart's slide, after its tags are written. Traced,
 * never acted on. See the call at the end of `groupAndTagAll`.
 *
 * ONE WAY IT CAN STILL TOUCH A WRITE, stated rather than engineered away. If the
 * origin-tag loop above throws part way through queueing, the writes it did
 * queue are left unsynced, and this sync is the one that carries them. Without
 * tracing they go out with the caller's next sync instead. Same writes, a
 * different batch; and a refusal among them would show here as "could not be
 * listed", with the host's own error text. No round has recorded that loop
 * throwing.
 */
async function lookAfterTheTags(
  context: PowerPoint.RequestContext,
  refresher: { it: Grouping; i: number }[],
  o: { wholeMatch: Set<number>; grouped: Set<number>; taggedOk: Set<number>; startedAt: number },
): Promise<void> {
  // The charts whose re-read ran every ask, never came back whole, and did not
  // group. A chart grouped from the subset its last read named is NOT here: its
  // members now sit inside the group and off the slide's top-level listing, so
  // `oursListed` could never reach `oursKnown` however fresh the view, and the
  // line would read a cleared view as a stale one.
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
        // THE ANSWER: how many of the chart's own shapes this listing names,
        // against how many we have ids for. `oursListed === oursKnown` with the
        // last re-read still stale says the tag batch is what cleared it.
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
