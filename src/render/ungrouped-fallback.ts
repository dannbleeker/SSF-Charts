/**
 * What to do when the shapes cannot be grouped: tag them where they stand and report what happened.
 */
import { loadedValue } from "./office-proxy-read";
import { trace } from "../core/trace";
import type { Grouping } from "./group-tag";
import { supports } from "./host-support";
import { applyAltText, wantsAltText } from "./shape-draw";
import { boundedSync } from "./host-deadline";
import { slideKeyFor } from "./run-state";

/**
 * Give an UNGROUPED chart what the group would have carried: the alt text, and
 * the ids of its other shapes (returned as the tag value to write, per item).
 *
 * The ids have to be read back from the host — a shape's id does not exist
 * client-side until it has been committed — so this costs one sync, paid only
 * where grouping was unavailable or refused. Without them an in-place update
 * deletes 1 of the chart's 13 shapes and redraws all 13, so an ungrouped chart
 * grows by a whole chart on every edit; with them the update deletes the set.
 *
 * Best-effort throughout: if this sync fails, the charts are already on the
 * slide and the config tag still lands in the phase after — only the alt text
 * and the leak-free update are lost, which is exactly today's behaviour.
 */
export async function ungroupedFallback(
  context: PowerPoint.RequestContext,
  items: Grouping[],
  tagTargets: (PowerPoint.Shape | undefined)[],
  grouped: Set<number>,
  freshMembers?: Map<number, PowerPoint.Shape[]>,
  wholeMatch?: Set<number>,
): Promise<(string | undefined)[]> {
  const partsJson: (string | undefined)[] = items.map(() => undefined);
  const loose = (i: number) => !grouped.has(i) && tagTargets[i];
  // Only a re-editable chart (one that gets a config tag, so a host with tags)
  // needs its parts written down; the update path is what reads them.
  const hasTags = supports("1.3");
  /**
   * The re-read's members where there are any, the drawing proxies otherwise.
   *
   * `it.created` are the proxies `addGeometricShape` handed back, and on the web
   * Office.js has by now rewritten their object paths to `shapes.getItem(id)` —
   * which is the call this host refuses. That is not a theory: `reading back an
   * ungrouped chart's shape ids` failed three times in the 2026-08-07 run with
   * `InvalidParam passed to GetItem(id)` at `errorLocation:
   * ShapeCollection.getItem`, and each failure cost that chart its
   * CHART_PARTS_TAG.
   *
   * Which matters more here than the name "fallback" suggests. PowerPoint on the
   * web ungroups every chart it cannot group, so on that host this path carries
   * EVERY chart — and a chart with no parts list is one whose in-place update
   * deletes its anchor and redraws all 24 shapes, leaving the other 23 behind.
   * The chart grows by a whole chart on every edit.
   *
   * `freshMembers` came out of a collection read, in `created` order by
   * construction (see the match above), so index 0 is still the anchor and
   * "everything after it is a part" still holds. A member of an `items` read is
   * the proxy pattern this host does honour — the same one `settleByCollection-
   * Read` relies on.
   *
   * WHOLE LISTS ONLY, since 2026-08-19. `freshMembers` also carries partial
   * matches now — the subset a host named, which the grouping loop above is
   * content to group — and a parts tag built from one of those NAMES FEWER
   * SHAPES THAN THE CHART DREW. The next update deletes the anchor and the parts
   * it can name, redraws all twenty-four, and leaves the unnamed ones behind, so
   * the chart grows by a few shapes on every edit. That is strictly worse than
   * the `created` list, whose ids may not resolve but at least describe the
   * whole chart. Only reachable when grouping THREW after a subset was chosen,
   * which is why it is a guard rather than an assertion.
   */
  const parts = (it: Grouping, i: number): PowerPoint.Shape[] =>
    ((wholeMatch?.has(i) ? freshMembers?.get(i) : undefined) ?? it.created).slice(1);
  const siblings = items.map((it, i) => (hasTags && loose(i) && it.opts.tagData ? parts(it, i) : []));
  const alt = items.map((it, i) => ({ it, i })).filter(({ it, i }) => loose(i) && wantsAltText(it.opts));
  if (!alt.length && !siblings.some((s) => s.length)) {
    // THE EXIT THAT LEAVES EVERY CHART WITHOUT A PARTS LIST. If this is the one
    // being taken, the cause is upstream of the read-back entirely: no chart was
    // loose with siblings to record.
    tracePartsOutcome(items, grouped, tagTargets, siblings, partsJson, "no loose chart had siblings");
    return partsJson;
  }
  // ROUND 181 SAYS THIS FAST PATH IS INERT, and the record should say so before
  // anyone reads the code and assumes otherwise.
  //
  // It shipped believing `it.created` carries loaded ids by the time the
  // fallback runs, on the strength of `withOwnId: 7` in the re-read trace. That
  // reading only exists when a REFRESH was asked for. Round 181 had no
  // `re-read named none` at all, the ids were unloaded, `needLoading` was full,
  // and the 5010 fired exactly as before — `gotPartsList: 0`, one loose chart,
  // no parts list. The early return below has never once been taken on a host.
  //
  // IT IS KEPT because it cannot cost anything: it only skips a call whose
  // answer is already in hand. It is NOT a fix, and the parts list is still 0.
  //
  // AND THE OBVIOUS NEXT STEP IS A TRAP THIS PROJECT HAS ALREADY PAID FOR.
  // "Just load the ids in the drawing batch" is exactly what `tagAnchorIndex`
  // investigated over four rounds and a host probe: **this host refuses a
  // creation handle once a `load()` has resolved it into `shapes.getItem(id)`**,
  // which is the mechanism behind `from: created` — 235 tagging failures, the
  // largest bucket in the archive. Loading ids earlier buys a parts list and
  // spends the tag write that makes the chart re-editable at all.
  //
  // So the parts list is blocked behind the same root as the grouping and the
  // re-read: **the collection read fails about 4.3% of the time**, and when it
  // fails everything downstream fails with it. Production: 2,135 charts grouped
  // by id-match, 97 re-reads that named none.
  //
  // NOT "the collection never works" — that was `shapes-items-count-honest`
  // (unreadable 140 of 156), which is measured on the SCRATCH SLIDE and is
  // strictly worse than a real one. Quoting it as a production fact is how a
  // call that works 95.7% of the time got written up as broken.
  //
  // One root, three symptoms, four percent of the time. Fix that and this fixes
  // itself; work around it here and the workaround costs more than the defect.
  //
  // THE IDS ARE SOMETIMES ALREADY HERE, and asking for them again is what costs
  // the parts list when they are.
  //
  // `withParts` is **0 across 872 charts in 156 rounds** — and the inference
  // drawn from that here, "CHART_PARTS_TAG has never once been produced on this
  // host", DOES NOT FOLLOW. Corrected 2026-09-07.
  //
  // `withParts` is incremented in the churn block, which sits after the
  // `continue` taken whenever `tryInPlaceUpdate` succeeds — so it only ever
  // sees charts whose in-place update was REFUSED. 3,048 successes skip it
  // against 2,002 refusals that reach it, and of those refusals **1,532 (77%)
  // are refused BECAUSE the chart has no parts list**. The counter asks "did
  // this chart have a parts list?" of a population three quarters of which is
  // there precisely because it did not.
  //
  // The production-side counter disagrees outright: `gotPartsList` is 35, not
  // zero, so lists ARE written. See `docs/BACKLOG.md`. What the exits below
  // describe is still real; what cannot be concluded from this number is that
  // the tag is never produced.
  //
  // The exits say why: 50 events died at
  // "the id read-back threw", `InvalidParam passed to GetItem(id)`, code 5010,
  // `errorLocation: ShapeCollection.getItem`. That is the sync below. Office.js
  // rewrites a created proxy's object path to `shapes.getItem(id)`, and this
  // host refuses that call — which the comment above `parts` has described
  // correctly for months while the code went on making it anyway.
  //
  // But the ids do not need re-reading. The pre-grouping re-read records
  // `withOwnId`, and it reads **7 of 7** on the very charts that then fail here:
  // `loadedValue(() => sh.id)` already answers on `it.created`. The drawing
  // batch's own sync populated them, and reading a populated property issues no
  // host call at all.
  //
  // So take what is there first and only ask for what is missing. A chart whose
  // siblings all carry ids now skips the sync entirely and keeps its parts list;
  // one whose ids really are absent behaves exactly as before. Nothing gets
  // worse, because the only change is NOT making a call whose answer is already
  // in hand.
  //
  // Why it matters more than "fallback" suggests: PowerPoint on the web ungroups
  // every chart it cannot group, so a chart with no parts list has its in-place
  // update delete the anchor and redraw all 24 shapes, leaving the other 23
  // behind. The chart grows by a whole chart on every edit.
  const needLoading = siblings.flat().filter((s) => !loadedValue(() => s.id));
  if (!needLoading.length && !alt.length) {
    siblings.forEach((shapes, i) => {
      const ids = shapes
        .map((s) => loadedValue(() => s.id))
        .filter((id): id is string => typeof id === "string" && id.length > 0);
      if (ids.length) partsJson[i] = JSON.stringify(ids);
    });
    tracePartsOutcome(items, grouped, tagTargets, siblings, partsJson, "the ids were already loaded");
    return partsJson;
  }
  try {
    // Queueing counts as best-effort too. `s.load("id")` and `applyAltText` are
    // ordinary property access on host proxies, and on the web those can throw
    // synchronously — from out here that rejected the whole PowerPoint.run and
    // failed an update whose shapes were already committed. The catch was
    // always meant to cover this: the comment below is the contract, and it is
    // just as true of a queue that faulted as of a sync that did.
    for (const s of needLoading) s.load("id");
    for (const { it, i } of alt) applyAltText(tagTargets[i]!, it.opts);
    // Labelled and bounded, like every other sync in this phase. This one was
    // neither — a bare `context.sync()` with no `step`, so an error escaping it
    // carried no `at=`, and no deadline, so a host that went quiet here hung the
    // whole insert with nothing on screen. It runs on EVERY web-host insert:
    // grouping is refused there, which is what puts every chart down this path.
    await boundedSync(context, "reading back an ungrouped chart's shape ids");
  } catch {
    /* no alt text or id read-back here — the chart is on the slide regardless */
    // AND SAY SO. This exit discards a parts list that was about to be built,
    // which is a different fault from never having had one — see
    // `tracePartsOutcome`.
    // SALVAGE WHAT WAS ALREADY IN HAND. The sync failing does not un-populate a
    // property the drawing batch already answered, and throwing the whole parts
    // list away because ONE sibling needed a re-read is how a chart that could
    // have named all seven of its shapes named none.
    siblings.forEach((shapes, i) => {
      const ids = shapes
        .map((s) => loadedValue(() => s.id))
        .filter((id): id is string => typeof id === "string" && id.length > 0);
      // WHOLE LISTS ONLY, the same rule the `parts` selector applies above: a
      // tag naming fewer shapes than the chart drew makes the next update strand
      // the unnamed ones, which is strictly worse than no tag at all.
      //
      // NOT COVERED BY THE SUITE, and said out loud rather than assumed.
      // Reaching this branch needs a host that populates SOME created-shape ids
      // in the drawing sync and then refuses the read-back, and the fake
      // populates none of them — so both this line and the fast path above are
      // unexercised, and dropping the `=== shapes.length` guard keeps the suite
      // green. The real host populates them (`withOwnId: 7` of 7 on the charts
      // that fail here), so only a round can exercise either.
      if (ids.length === shapes.length && ids.length) partsJson[i] = JSON.stringify(ids);
    });
    tracePartsOutcome(items, grouped, tagTargets, siblings, partsJson, "the id read-back threw");
    return partsJson;
  }
  siblings.forEach((shapes, i) => {
    // Read past a sibling the host did not answer for, rather than out of the
    // whole insert. This runs AFTER the sync above and outside its catch, so a
    // raw read here threw straight through `groupAndTagAll` into a caller whose
    // chart was already drawn — and the parts list it was building is the one
    // thing that makes an ungrouped chart deletable as a unit.
    const ids = shapes
      .map((s) => loadedValue(() => s.id))
      .filter((id): id is string => typeof id === "string" && id.length > 0);
    if (ids.length) partsJson[i] = JSON.stringify(ids);
  });
  tracePartsOutcome(items, grouped, tagTargets, siblings, partsJson, "read the ids back");
  return partsJson;
}

/**
 * Say how many charts left this function with a parts list, and why the rest did
 * not.
 *
 * WHY THIS EXISTS — AND WHAT IT HAS SINCE ANSWERED.
 *
 * Written when the in-place chart update had never once succeeded: 0 times
 * against 1301 fallbacks across 117 archived rounds, its own stated reason "the
 * chart has no parts list" 12 times out of 13. **That is no longer true** — the
 * update now runs 11 of 13 attempts every round (see `groupMembersInOrder`,
 * which reads a grouped chart's members instead of demanding a parts list). The
 * sentence is kept in corrected form rather than deleted because the counters
 * below were built to settle it and did.
 *
 * At the time, NOTHING RECORDED WHETHER A PARTS LIST WAS EVER BUILT, so the
 * archive could not tell apart:
 *
 *   - never built, because the chart was grouped and a grouped chart is not
 *     `loose`, so no siblings are collected for it at all;
 *   - built and then lost, because the id read-back sync threw and the catch
 *     returns an all-undefined list;
 *   - built, written, and not found again by the update path.
 *
 * Three different faults with three different fixes, and a day of archive
 * mining cannot separate them. That is the definition of an observability gap:
 * the evidence needed to choose was never written down.
 *
 * `where` names the exit taken, because two of the three returns above are early
 * ones and a count without its exit cannot distinguish them either.
 *
 * THE ANSWER, over 607 events across 29 rounds, once `poolPartsListOutcome` was
 * finally written to read them:
 *
 *   346  grouped, so not loose — correct by design, a group needs no parts list
 *   223  no charts in the call at all
 *    36  the id read-back THREW — the real failure, about 1.2 per round
 *     2  reached the normal exit and still produced nothing
 *
 * `gotPartsList` is 0 on all 607, and taken alone that reads as a path that has
 * never once worked. 569 of the 607 are cases where a parts list is not WANTED.
 * The counter that separates them is `where`, and it sat unread in the same
 * object for 29 rounds — which is the fault this instrument was built to cure,
 * committed against the instrument itself.
 *
 * IT IS NO LONGER ZERO, re-measured 2026-09-05 over the whole archive: **21 of
 * 5,720** events, across 15 rounds. Small, but not never — and ten of the
 * twenty-one are in the last fifteen rounds (390, 391×3, 395, 402×5), which is
 * a cluster rather than a trickle. The `where` they came from is the surprise:
 * sixteen are `the id read-back threw`, the exit this file describes as the one
 * that produces nothing. It produces something about a third of the time it
 * fires.
 *
 * DO NOT READ THIS AS `withParts`. They are different questions and an audit
 * conflated them on 2026-09-05. `gotPartsList` is charts that PRODUCED a parts
 * list here; `withParts` (`renderShapesChunked`'s churn map) is charts found to
 * HAVE one later, on the update path, read back off the deck. The second is
 * still **0 across 1,370 events**, so the comment above it stands. Both being
 * true at once is the finding: the list is produced twenty-one times and read
 * back none, so whatever is written is not what a later update looks for.
 */
function tracePartsOutcome(
  items: Grouping[],
  grouped: Set<number>,
  tagTargets: (PowerPoint.Shape | undefined)[],
  siblings: PowerPoint.Shape[][],
  partsJson: (string | undefined)[],
  where: string,
): void {
  /**
   * NOTHING TO REPORT AN OUTCOME FOR, so do not report one.
   *
   * 3,000 of the 6,179 archived `parts list outcome` events carry `charts: 0` —
   * an outcome traced for an empty item list. Nearly half the population is a
   * no-op, and it corrupts every denominator computed off this event, including
   * the "640 of these carry the id read-back threw" figure that started a whole
   * evening's enquiry.
   *
   * IT IS A REGRESSION WITH A BOUNDARY. Rounds 142-145 have none; round 146,
   * build `2521d23` ("Write node 0 to the group's anchor, not to the group"),
   * has three — and the total stayed at 21, so three events did not appear, they
   * CONVERTED from carrying charts to carrying none. It is twelve of thirty-two
   * per round now.
   *
   * Guarded here rather than at the call sites because there are three of them
   * and they are the paths a future exit will be added beside.
   *
   * NO TEST KILLS THIS MUTANT, and that is recorded rather than papered over.
   * An assertion was written in `web-host.test.ts` that no event may carry
   * `charts: 0`; it passed with the guard AND without it, because the double
   * never reaches `groupAndTagAll` with an empty item list. A test that cannot
   * fail is worth less than the sentence saying so, and teaching the fake to
   * produce the case would mean building the double around the bug.
   *
   * WHAT CONFIRMS IT IS A ROUND, AND IT DID. Rounds 415-418 each carry 12
   * zero-chart events out of ~33. Round 419, the first on a build with this
   * guard, carries **0 zero-chart and 21 real** — the prediction written here
   * before the round ran, met exactly. The archive said so without anyone
   * asserting anything, which is what a round is for.
   */
  if (!items.length) return;
  trace("draw", "parts list outcome", {
    where,
    charts: items.length,
    /**
     * WHICH SLIDE, because without it the archive cannot answer the question
     * this event most needs answered.
     *
     * 640 of these carry `the id read-back threw`, and 639 of those are code
     * 5010 — the same `InvalidParam passed to GetItem(id)` that a controlled
     * experiment on 2026-09-06 pinned to a slide's PROVENANCE: a shape drawn
     * onto any slide the add-in introduced cannot be tagged from a later run,
     * however that slide arrived, while the document's own slides are fine
     * (same deck, seconds apart: slide 0 tags, slide 5 throws).
     *
     * "ONE FIELD CLOSES THAT" STOOD HERE AND IS FALSE, measured the same day
     * it was written. The field is still right to record; what it cannot do is
     * settle the question, and the reason is the harness rather than the field.
     *
     * The archive already carried the slide id all along, inside
     * `debugInfo.fullStatements` (`slides.getItem("262#1236456497")`). Joined
     * against each round's own `deck.newSlides`, **1,361 of 1,369 5010-bearing
     * events sit on a slide the add-in had added that round, and none on a
     * slide the document already had**. That reads as confirmation and is not,
     * because of the denominator beside it: of ~9,600 `batch issued` events in
     * 385 rounds, **the add-in drew on a slide it had not itself added TWICE**
     * — 8,221 named an added slide, 883 reported the sentinel, and 863 of
     * those 883 are recoverable from the next batch of the same draw, also
     * added. The sentinel hides no second arm; there is no second arm.
     *
     * So every 5010 here is on an added slide because there is almost nothing
     * else in this pool to draw on. The controlled experiment stays the only
     * evidence that separates a slide's PROVENANCE from the created-proxy
     * rewrite this file blames a few hundred lines up: in the archive those
     * two are never apart. Scoring the claim on this pool would be the same
     * error as a number checked against its own fitting data.
     *
     * WHAT WOULD ACTUALLY ANSWER IT is a scenario that draws onto a slide the
     * document already had. There is not one — which is a coverage fact worth
     * more than this field is. Re-derive any of it with
     * `node scripts/slide-provenance.mjs`.
     *
     * `slideKeyFor` is the same accessor `batch issued` uses, so the two are
     * comparable — and it falls back to the `(visible)` sentinel rather than
     * throwing, which is also the caveat: a first batch that has not yet been
     * told its slide reports the sentinel, exactly as it does there.
     *
     * AND IT IS EMPTY WHEN `items` IS, which round 414 — the first round to
     * carry the field — put at 12 of 32 events. An empty join is not a slide
     * nobody could name; it is an outcome traced for no charts at all. Read
     * `""` as "not applicable" and `(visible)` as "not answered yet", because
     * conflating those two is how a denominator goes wrong.
     *
     * CROSS-CHECKED, so "it records the slide" is measured rather than
     * asserted. Rounds 414 and 415 each produced one `the id read-back threw`,
     * and in both the field agreed exactly with the slide named independently
     * inside the neighbouring 5010's `debugInfo.fullStatements` —
     * `258#707172623` and `258#4078365002`. Two readings, different code
     * paths, same answer. Two events is not many; it is two more than the
     * field had before it was believed.
     */
    slides: [...new Set(items.map((it) => slideKeyFor(it.opts, it.getSlide)))].join(","),
    // The three states a chart can be in, counted rather than inferred.
    groupedSoNotLoose: items.filter((_, i) => grouped.has(i)).length,
    noTagTarget: items.filter((_, i) => !grouped.has(i) && !tagTargets[i]).length,
    looseWithNoSiblings: items.filter((_, i) => !grouped.has(i) && tagTargets[i] && !siblings[i]?.length).length,
    gotPartsList: partsJson.filter(Boolean).length,
  });
}
