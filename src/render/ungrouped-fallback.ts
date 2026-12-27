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
 * Give an UNGROUPED chart what the group would have carried: the alt text, and the ids of its other shapes (returned as the tag value
 * to write, per item). The ids have to be read back from the host (a shape's id does not exist client-side until it is committed),
 * so this costs one sync, paid only where grouping was unavailable or refused. Without them an in-place update deletes 1 of the
 * chart's shapes and redraws all of them, so an ungrouped chart grows by a whole chart on every edit.
 *
 * Best-effort: if this sync fails the charts are already on the slide and the config tag still lands in the phase after; only the
 * alt text and the leak-free update are lost.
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
   * The re-read's members where there are any, the drawing proxies otherwise. `it.created` are the proxies `addGeometricShape` handed
   * back, and on the web Office.js has by now rewritten their object paths to `shapes.getItem(id)`, which this host refuses
   * (`InvalidParam passed to GetItem(id)` at `ShapeCollection.getItem`: three charts in one measured run each lost their
   * CHART_PARTS_TAG). PowerPoint on the web ungroups every chart it cannot group, so there this path carries EVERY chart.
   *
   * `freshMembers` came out of a collection read, in `created` order, so index 0 is still the anchor and "everything after it is a
   * part" holds; a member of an `items` read is the proxy pattern this host honours.
   *
   * WHOLE LISTS ONLY: `freshMembers` also carries partial matches (the subset a host named, which the grouping loop is content to
   * group), and a parts tag built from one names FEWER SHAPES THAN THE CHART DREW, so the next update leaves the unnamed ones behind.
   * That is worse than the `created` list, whose ids may not resolve but describe the whole chart. Only reachable when grouping
   * THREW after a subset was chosen, so it is a guard, not an assertion.
   */
  const parts = (it: Grouping, i: number): PowerPoint.Shape[] =>
    ((wholeMatch?.has(i) ? freshMembers?.get(i) : undefined) ?? it.created).slice(1);
  const siblings = items.map((it, i) => (hasTags && loose(i) && it.opts.tagData ? parts(it, i) : []));
  const alt = items.map((it, i) => ({ it, i })).filter(({ it, i }) => loose(i) && wantsAltText(it.opts));
  if (!alt.length && !siblings.some((s) => s.length)) {
    // The exit that leaves every chart without a parts list. If it is taken the cause is upstream of the read-back: no chart was
    // loose with siblings to record.
    tracePartsOutcome(items, grouped, tagTargets, siblings, partsJson, "no loose chart had siblings");
    return partsJson;
  }
  // Take the ids already there first, and only ask for what is missing. The drawing batch's own sync populates `it.created`'s ids on
  // the real host (measured: the pre-grouping re-read read `withOwnId` 7 of 7 on charts that then failed here), and reading a
  // populated property issues no host call. A chart whose siblings all carry ids skips the sync and keeps its parts list; one whose
  // ids are absent behaves as before. This early return was inert in one measured round (the ids were unloaded and the 5010 fired as
  // usual), so it is not a fix for a missing parts list.
  //
  // The parts list shares a root with grouping and the re-read: the collection read fails about 4.3% of the time (measured over
  // production: 97 re-reads that named none against 2,135 charts grouped by id-match), and everything downstream fails with it. That
  // the collection "never works" is a scratch-slide result, not a production fact.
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
    // Queueing is best-effort too: `s.load("id")` and `applyAltText` are property access on host proxies, and on the web can throw
    // synchronously, which rejected the whole run and failed an update whose shapes were already committed.
    for (const s of needLoading) s.load("id");
    for (const { it, i } of alt) applyAltText(tagTargets[i]!, it.opts);
    // Labelled and bounded like every other sync in this phase: a host that went quiet here would hang the whole insert. It runs on
    // EVERY web-host insert, because grouping is refused there.
    await boundedSync(context, "reading back an ungrouped chart's shape ids");
  } catch {
    /* no alt text or id read-back here — the chart is on the slide regardless */
    // Say so: this exit discards a parts list that was about to be built, a different fault from never having had one (see
    // `tracePartsOutcome`). Salvage what was already in hand: the sync failing does not un-populate a property the drawing batch
    // already answered, and discarding the whole list because ONE sibling needed a re-read would name none of a chart's shapes.
    siblings.forEach((shapes, i) => {
      const ids = shapes
        .map((s) => loadedValue(() => s.id))
        .filter((id): id is string => typeof id === "string" && id.length > 0);
      // WHOLE LISTS ONLY, the same rule the `parts` selector applies: a tag naming fewer shapes than the chart drew makes the next
      // update strand the unnamed ones, which is worse than no tag. Not covered by the suite: reaching this branch needs a host that
      // populates SOME created-shape ids in the drawing sync and then refuses the read-back, and the fake populates none, so dropping
      // the `=== shapes.length` guard keeps the suite green.
      if (ids.length === shapes.length && ids.length) partsJson[i] = JSON.stringify(ids);
    });
    tracePartsOutcome(items, grouped, tagTargets, siblings, partsJson, "the id read-back threw");
    return partsJson;
  }
  siblings.forEach((shapes, i) => {
    // Read past a sibling the host did not answer for, rather than out of the whole insert: this runs AFTER the sync, outside its
    // catch, so a raw read here threw through `groupAndTagAll` into a caller whose chart was already drawn.
    const ids = shapes
      .map((s) => loadedValue(() => s.id))
      .filter((id): id is string => typeof id === "string" && id.length > 0);
    if (ids.length) partsJson[i] = JSON.stringify(ids);
  });
  tracePartsOutcome(items, grouped, tagTargets, siblings, partsJson, "read the ids back");
  return partsJson;
}

/**
 * Say how many charts left `ungroupedFallback` with a parts list, and why the rest did not. `where` names the exit taken, because a
 * count without its exit cannot separate a chart that was grouped (so not loose, no list wanted), one whose id read-back threw (a
 * list was about to be built and was lost) and one that reached the normal exit and still produced nothing; `gotPartsList` alone
 * reads as a path that never works when most events are cases where a list is not WANTED.
 *
 * `gotPartsList` is not the update path's `withParts`: the first counts charts that PRODUCED a list here, the second charts found to
 * HAVE one later, read back off the deck.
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
   * Nothing to report an outcome for, so do not report one: an outcome traced for an empty item list is a no-op that corrupts every
   * denominator computed off this event (about half of 6,179 archived events carried `charts: 0`). Guarded here rather than at the
   * three call sites, which are the paths a future exit will be added beside. No test kills this mutant: an assertion that no event
   * may carry `charts: 0` passed with the guard and without it, because the double never reaches `groupAndTagAll` with an empty list.
   */
  if (!items.length) return;
  trace("draw", "parts list outcome", {
    where,
    charts: items.length,
    /**
     * Which slide, so the archive can say where a failure happened. `slideKeyFor` is the accessor `batch issued` uses, so the two are
     * comparable; it falls back to the `(visible)` sentinel rather than throwing, so a first batch not yet told its slide reports the
     * sentinel. Empty when `items` is: read `""` as "not applicable" and `(visible)` as "not answered yet".
     *
     * Context for the 5010s behind `the id read-back threw`: a controlled experiment pinned them to a slide's PROVENANCE (a shape
     * drawn onto a slide the add-in introduced cannot be tagged from a later run, while the document's own slides are fine), but the
     * archive cannot confirm it, because the add-in almost never drew on a slide it had not added, so provenance and the
     * created-proxy rewrite are never apart there. A scenario that draws onto a slide the document already had would settle it.
     */
    slides: [...new Set(items.map((it) => slideKeyFor(it.opts, it.getSlide)))].join(","),
    // The three states a chart can be in, counted rather than inferred.
    groupedSoNotLoose: items.filter((_, i) => grouped.has(i)).length,
    noTagTarget: items.filter((_, i) => !grouped.has(i) && !tagTargets[i]).length,
    looseWithNoSiblings: items.filter((_, i) => !grouped.has(i) && tagTargets[i] && !siblings[i]?.length).length,
    gotPartsList: partsJson.filter(Boolean).length,
  });
}
