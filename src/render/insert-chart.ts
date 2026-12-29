/**
 * Inserting a chart's scene onto a slide, and onto a fresh slide of its own.
 *
 * A success means the slide holds the chart asked for, and every caveat says what was left: a chart the host would not
 * tag (`lost`), one whose list of parts was not saved (`partsUnlisted`), one whose group holds only the shapes the host
 * named (`looseShapes`), and a failed draw's debris, which a listing that shows less than the draw committed cannot
 * clear (`draw-debris.ts`).
 */
import { READBACK_TIMEOUT_MS } from "./host-timing";
import type { Scene } from "../core/scene";
import { trace, traceAbout } from "../core/trace";
import { sceneFingerprint } from "../core/scene-diff";
import { loadedValue } from "./office-proxy-read";
import type { EditTarget, InsertOptions, InsertPhase, SlideThunk } from "./render-types";
import { drawKey, noteAgendaSlides, notePictureRefused, noteUnnamedInsert, noteUnnamedInsertLeft } from "./run-state";
import { explainUnnamedInsert } from "./unnamed-insert";
import { ppRun, step } from "./host-run";
import {
  addSlides,
  askWhatTheDeckStillHolds,
  blankLayoutTarget,
  countSlideShapesOnce,
  deleteSlideById,
  getTargetSlide,
  slideIds,
} from "./deck-slides";
import { needsPreGroupRefresh, renderShapesChunked } from "./render-shapes";
import { groupAndTagAll } from "./group-tag";
import { insertedGroupOnTheSlide } from "./new-chart-proof";
import { rememberNamedShape } from "./named-shape";
import { settleUntaggedCharts } from "./settle";
import { isStopped } from "./run-stop";
import { askUntil, followSlide, listUntilHeld, noteChartWentToTheSelectedSlide } from "./own-slide";
import { unwinding } from "./view-settle";
import { afterSettle } from "./update-answer";
import { deleteShapesById } from "./shape-sweep";
import { assertDrawable } from "./scene-limit";
import { identifyDrawDebris, pictureLeftover, slideShapeIds } from "./draw-debris";
import { HOST_STALLED_HELP, isTimeout, joinSentences, boundedSync } from "./host-deadline";
import { say, sayCount } from "./said";
import { listingWasWhole } from "./listing-whole";
import { keepPartsListed } from "./parts-list-kept";
import { pushAll } from "../core/agg";
import { incompleteAgendaSlides } from "./agenda-landed";

export async function insertSceneIntoSlide(
  scene: Scene,
  opts: InsertOptions = {},
  onPhase?: (phase: InsertPhase, detail?: string) => void,
): Promise<EditTarget | null> {
  assertDrawable(scene);
  try {
    return await traceAbout(drawKey(), () => insertSceneIntoSlideInner(scene, opts, onPhase));
  } catch (err) {
    // The offer falls back rather than failing when the slide it was given has stopped existing: `offerOwnSlide` adds a slide and
    // passes its id here, and measured at 4:3 that slide is gone by the next sync of the same context, before one shape is issued
    // (`askWhatTheDeckStillHolds` asks). The chart then lands on the slide the user was already looking at. This does not repair the
    // host bug, it stops the product dying of it. One retry only: it carries no `slideId`, so `index` stays -1 and nothing can set the
    // flag again. The EditTarget it returns names the slide actually drawn on.
    if (!opts.slideId || !(err as { ownSlideVanished?: boolean } | null)?.ownSlideVanished) throw err;
    trace("insert", "the slide added for this chart is gone — drawing on the visible slide instead", {
      slideId: opts.slideId,
      nodes: scene.nodes.length,
    });
    noteChartWentToTheSelectedSlide(opts.slideId);
    return traceAbout(drawKey(), () => insertSceneIntoSlideInner(scene, { ...opts, slideId: undefined }, onPhase));
  }
}

/** What the config write says about the chart: not written (`no-config`), or written on an anchor whose grouping nobody answered (`unknown-shape`, see `group-tag.ts`). */
function configLostOf(tagged: { tagged?: boolean; groupUnconfirmed?: true } | undefined) {
  if (!tagged?.tagged) return { lost: "no-config" as const };
  return tagged.groupUnconfirmed ? { lost: "unknown-shape" as const } : {};
}

/**
 * What a failed draw owes before its error goes on: whether its slide is gone, which is told by a flag on the error (the caller draws
 * again on the selected slide), and otherwise its loose shapes taken back.
 */
async function settleFailedDraw(
  err: unknown,
  draw: {
    getSlide: SlideThunk;
    slideName: () => string | undefined;
    index: number;
    askedFor: string | undefined;
    drawn: PowerPoint.Shape[];
    before: Awaited<ReturnType<typeof slideShapeIds>>;
  },
): Promise<void> {
  const { getSlide, slideName, index, askedFor, drawn, before } = draw;
  // A listing taken between two batches already said so.
  if ((err as { ownSlideVanished?: boolean } | null)?.ownSlideVanished) return;
  // Asked at the moment it matters; free unless the draw already failed.
  // The batch that failed may have renamed the slide, or it is no longer in the deck: found out before it is asked for by name.
  // A context that timed out answers nothing more, so the deck is asked in a fresh one then.
  const gone = await getSlide.prove?.(isTimeout(err) ? slideIds : undefined).then(
    () => false,
    () => true,
  );
  const reading = gone ? "gone" : index >= 0 ? await askWhatTheDeckStillHolds(slideName(), index) : "unreadable";
  // The slide is gone, so this is recoverable. The caller is told by a flag on the error, because retrying inside this `ppRun`
  // would nest a context inside a failed one.
  // `reading === "gone"` is the whole guard. A "nothing committed yet" test counted from `onBatch` never held, because `sending` is
  // reported BEFORE the sync (it read 10 before the first batch failed) and `sink` fills at queue time; the fake failed earlier,
  // at `getSlide()`, and hid that. None is needed: a double draw is possible only while the slide survives, which "gone" excludes,
  // and "gone" means the listing lacks the id (`askWhatTheDeckStillHolds`), not that the index ran past the end.
  trace("insert", "the draw failed — deciding whether it can be re-run", {
    reading,
    recoverable: reading === "gone",
  });
  if (reading === "gone" && err && typeof err === "object") {
    (err as { ownSlideVanished?: boolean }).ownSlideVanished = true;
  }
  // A fresh insert has nothing before it to keep: what it drew is loose, untagged shapes that
  // the next Insert would land beside. Taken back unless the user stopped it (a Stop keeps
  // what was drawn, as the pane says) or the slide itself is gone (nothing left to sweep).
  if (!isStopped(err) && reading !== "gone") {
    // `unwinding`: a Stop pressed during the sweep's wait for the view must not abandon the sweep.
    await unwinding(() => sweepFailedDraw(err, slideName() ?? askedFor, drawn, before));
    // Silence is not a clean failure: the host may have lost, or may yet apply, what it acknowledged. Said last.
    if (isTimeout(err)) appendToError(err, say(HOST_STALLED_HELP));
  }
}

async function insertSceneIntoSlideInner(
  scene: Scene,
  opts: InsertOptions = {},
  onPhase?: (phase: InsertPhase, detail?: string) => void,
): Promise<EditTarget | null> {
  // Stamp what this draw produces, so the chart's next update can diff against the scene actually on the slide. A caller that set
  // its own wins.
  opts = { sceneTag: sceneFingerprint(scene), ...opts };
  // What the pane reads after an insert is about this draw, and not about one before it that ended on a slide that is gone.
  noteUnnamedInsert("tagged");
  noteUnnamedInsertLeft({});
  notePictureRefused(false);
  onPhase?.("context");
  // Filled inside the run, acted on after it: a chart whose config tag the drawing context could not write is settled and tagged
  // from a fresh context (`settleAndTagChart`).
  const untagged: { key: string; slideId: string; tagData: string; shapeId?: string }[] = [];
  // Charts whose config add the drawing context accepted and only its readback failed: not refused (see `afterSettle`).
  const unconfirmed = new Set<string>();
  const inserted = await ppRun(async (context) => {
    // `getSlide` below re-acquires the slide on every call once the index resolves; without one it returns the single handle taken
    // below. A per-batch handle on that held path was tried and reverted: `groupAndTagAll` re-reads the slide's shape collection
    // through this same thunk one sync before it groups, and a shape proxy carries its parent's path, so a fresh handle per batch
    // orphaned every re-read member (measured on a 40-shape chart: ungrouped, no CHART_PARTS_TAG, and the next edit left 39 old shapes
    // under the new chart, 41 becoming 79).
    //
    // A new slide's id is not durable until the slide settles: the add-time id (`4123571114#123571113`) becomes another one
    // (`256#2587447327`), and passing it fails silently, because `getItem` returns a proxy synchronously and the GeneralException
    // arrives at this draw's first sync. So `addSlideForChart` goes through `addSlides`, which returns only after a FRESH context
    // confirmed the deck grew, and diffs `slideIds()`.
    //
    // A named slide is targeted by index: where both probes answered cleanly, by-id threw while by-index worked in 198 of 318 rounds
    // (by-index threw while by-id worked in 3), and a proxy re-used across syncs threw in 313 of 342. Passing the id made an accepted
    // `offerOwnSlide` fail with GeneralException at `SlideCollection.getItem` on the first batch. The listing is where the id resolves
    // (`getItem` refuses it, `items.findIndex` finds it), at the cost of one sync on a path the user asked for. The thunk
    // re-acquires on every call rather than closing over a proxy, which is what `renderShapesChunked` asks of a thunk.
    let index = -1;
    // The deck ANSWERED, every id in the answer was readable, and the id is not among them: the slide is not in the deck. Not the same
    // as `index === -1`, which an unanswered listing or one with unreadable ids leaves too.
    let notInTheDeck = false;
    let followed: SlideThunk | undefined;
    if (opts.slideId) {
      // A slide the add reported is waited for: the deck's listing lags the add.
      const listed = await listUntilHeld(context, opts.slideId);
      ({ index, notInTheDeck } = listed);
      if (index >= 0) followed = followSlide(context, opts.slideId, index, listed.ids);
      trace("insert", "resolved the target slide to an index", { slideId: opts.slideId, index });
      if (notInTheDeck) {
        trace("insert", "the slide named for this chart is not in the deck — drawing on the selected slide", {
          slideId: opts.slideId,
          deckSlides: listed.ids.length,
        });
        noteChartWentToTheSelectedSlide(opts.slideId);
      }
    }
    // Both come from the index once it resolves: with `undefined` here the id read would be the SELECTED slide's and go out on the
    // `EditTarget`. The thunk re-acquires on every call; this single handle exists only to carry the id out.
    // An id the listing did not hold is not handed to `getTargetSlide`: on the real host its `getItem` returns a proxy and a dead id
    // is refused at the first sync that uses it, inside `renderShapesChunked`, where nothing falls back to the selected slide as
    // `InsertOptions.slideId` promises. So when the deck has just said the slide is absent, no id is passed. A listing that did not
    // answer still gets the id: the slide may well be there, and the draw's own error is the honest outcome if it is not.
    const slide = followed?.() ?? getTargetSlide(context, notInTheDeck ? undefined : opts.slideId);
    slide.load("id");
    const getSlide: SlideThunk = followed ?? (() => slide);
    // The slide's own name, which a host may change under the draw: the followed one, or what the load above answered.
    const slideName = () => followed?.slideName?.() ?? loadedValue(() => slide.id);
    onPhase?.("queue", `${scene.nodes.length} nodes`);
    // Committed in batches: the whole scene in one sync is what a live canvas will not take (see renderShapesChunked).
    let created: Awaited<ReturnType<typeof renderShapesChunked>>;
    // Filled as the shapes are queued; only the batches that committed have an id.
    const drawn: PowerPoint.Shape[] = [];
    // What the slide held before the first shape was queued, so a draw that fails can be told from
    // the slide's own listing even when the host will not read its ids back. See `draw-debris.ts`.
    const before = await slideShapeIds(context, getSlide);
    try {
      created = await step("drawing the chart's shapes", () =>
        renderShapesChunked(
          context,
          getSlide,
          scene,
          opts,
          (sending, total) => onPhase?.("commit", `${sending} of ${total} shapes`),
          drawn,
        ),
      );
    } catch (err) {
      await settleFailedDraw(err, { getSlide, slideName, index, askedFor: opts.slideId, drawn, before });
      throw err;
    }
    // Shapes are committed by now, so grouping/tagging (which some hosts,
    // notably PowerPoint on the web, don't support) can't roll back the chart.
    onPhase?.("group");
    const [answered] = await step("grouping and tagging the new chart", () =>
      groupAndTagAll(context, [
        {
          getSlide,
          created,
          opts: { ...opts, altText: scene.desc, altTitle: scene.title },
          // Any chart that will be GROUPED, not only one that crossed a sync boundary: this host refuses a creation proxy for
          // addGroup whatever its age (see `needsPreGroupRefresh`).
          refreshShapes: needsPreGroupRefresh(created, opts),
        },
      ]),
    );
    // Deleted while the chart was grouped, the steps above had nothing to say of it: the chart is drawn again elsewhere. Before the
    // next look, which finds the slide by its name.
    await getSlide.prove?.();
    // ANSWERED IS NOT LANDED: a group the slide does not list is loose shapes (`new-chart-proof.ts`).
    const tagged = await insertedGroupOnTheSlide(answered, {
      slideId: slideName(),
      drawnIds: created.flatMap((sh) => loadedValue(() => sh.id) ?? []),
    });
    onPhase?.("done");
    // Hand back an edit target, so a caller that inserted as a RECOVERY (see updateChartResilient) can keep the chart editable.
    // Null only when there is no id at all; `lost` says whether the chart carries its config, so the caller can tell a re-editable
    // chart from one without.
    const t = tagged?.target;
    // A host that did not answer leaves nothing to re-open.
    const slideId = slideName();
    if (!t || typeof slideId !== "string") {
      // Said, so a silent skip is distinguishable from a settle that ran and failed: a chart that reaches here is never pushed to
      // `untagged`, because the push needs BOTH `t.id` and `slideId` (a settle re-opens the slide to find the shape). No `t` is a chart
      // with no identity; a good `t` with an unreadable slide id is one we can name but not place. Null cannot say whether the chart on
      // the slide carries its config, so the slide is asked and the pane reads the answer (`unnamed-insert.ts`).
      await explainUnnamedInsert({ target: t, slideId, tagged: tagged?.tagged, opts, before, drawn: created.length });
      // The shapes no group held are on the slide whether or not an id came back: said with the picture's leftover, from the same place.
      noteUnnamedInsertLeft({ ...pictureLeftOf(drawn, before), ...looseLeftOf(tagged) });
      return null;
    }
    if (!tagged?.tagged && opts.tagData) untagged.push({ key: t.id, slideId, tagData: opts.tagData, shapeId: t.id });
    if (!tagged?.tagged && tagged?.tagUnconfirmed) unconfirmed.add(t.id);
    // An id this host has agreed to name (`namedShape`): recorded only when the tag WROTE, since that is the evidence the host
    // accepted a write through this id.
    if (tagged?.tagged) rememberNamedShape(slideId, t.id);
    return {
      slideId,
      shapeId: t.id,
      left: t.left,
      top: t.top,
      partIds: tagged?.partIds,
      ...(tagged?.nonce ? { nonce: tagged.nonce } : {}),
      origin: { left: opts.left ?? 60, top: opts.top ?? 90, anchorLeft: t.left, anchorTop: t.top },
      ...configLostOf(tagged),
      ...looseLeftOf(tagged),
      ...pictureLeftOf(drawn, before),
    };
  });
  return settleInsertedChart(inserted, untagged, unconfirmed);
}

/** The loose shapes a chart's grouping left (`looseShapes`, and `looseUngrouped` when no group held it), as the fields of `UpdateLeft`. */
function looseLeftOf(
  tagged: { loose?: number; looseUngrouped?: boolean; missing?: number } | undefined,
): Partial<EditTarget> {
  const missing = tagged?.missing ? { missingShapes: tagged.missing } : {};
  if (!tagged?.loose) return missing;
  return { looseShapes: tagged.loose, ...(tagged.looseUngrouped ? { looseUngrouped: true as const } : {}), ...missing };
}

/**
 * The tail of an Insert: settle the config tags the drawing context lost, and answer the target as the settle left it.
 * `unconfirmed` holds the charts whose config add the drawing context accepted and only its readback failed.
 */
async function settleInsertedChart(
  inserted: EditTarget | null,
  untagged: { key: string; slideId: string; tagData: string; shapeId?: string }[],
  unconfirmed: ReadonlySet<string>,
): Promise<EditTarget | null> {
  // After the run, never inside it: the context that could not write the tag is
  // the one thing that certainly cannot write it now.
  const nonces = new Map<string, string>();
  const blind = new Set<string>();
  const unanswered = new Set<string>();
  const settled = (await settleUntaggedCharts(untagged, blind, nonces, unanswered)).size;
  // A chart that is re-editable again must not still be reported lost (`lost: "no-config"` makes the pane say the chart cannot be
  // re-opened). Decided from the settle's own committed sync, the same bar `taggedOk` uses inside the drawing context.
  if (inserted?.lost === "no-config" && settled > 0) {
    const { lost: _lost, ...reEditable } = inserted;
    // The settle wrote the config alone; the parts list rode the tag sync that was refused.
    // The settle gave the anchor a nonce with the config, so the target names it (a nonce-less target is proven by presence alone).
    const nonce = nonces.get(reEditable.shapeId);
    return keepPartsListed(nonce ? { ...reEditable, nonce } : reEditable);
  }
  // The settle did not land, and the same rule Update applies (`afterSettle`): its look was blind (or its write never answered),
  // and the drawing context's own add was not refused, so nothing says the config is missing. Not "no config": unknown.
  if (inserted?.lost === "no-config" && settled === 0) {
    const id = inserted.shapeId;
    return afterSettle(inserted, {
      settled: false,
      untargeted: false,
      blind: blind.has(id),
      refused: !unconfirmed.has(id) && !unanswered.has(id),
    });
  }
  return inserted;
}

/**
 * Add one blank slide for a chart to go on, and name it. `null` if it did not.
 *
 * For the slow-insert offer: measured, adding to a loaded slide costs about 24s where a new slide costs about 0.75s. The add goes
 * THROUGH `addSlides`, not around it: this host drops add() calls, and `addSlides` retries, re-reads the count from a fresh context,
 * returns thunks only for slides that landed and books the shortfall into `lastAddsLost`. `null` on every failure, because the
 * caller's fallback is to insert where the user originally asked: losing the offer is a nuisance, losing the chart is not.
 * `addSlideForChartOutcome` says besides whether a slide may be in the deck all the same.
 */
export async function addSlideForChart(): Promise<string | null> {
  return (await addSlideForChartOutcome()).slideId;
}

/** What `addSlideForChartOutcome` found: the new slide's id, or `null`, and then whether the deck may hold a blank slide nobody named. */
export interface SlideForChart {
  slideId: string | null;
  /** The add was committed (or reported landed) and no slide could be named: `false` when nothing was added, or the slide is named. */
  mayHaveAdded: boolean;
}

/** `addSlideForChart`, told apart: "no slide was added" from "a slide may have been added and could not be found" (nothing here takes one back). */
export async function addSlideForChartOutcome(): Promise<SlideForChart> {
  // `added` is what `addSlides` handed out; a throw before it is told by `progress`: the adds were committed, or refused.
  const progress = { committed: false };
  let added: boolean | undefined;
  const gave = (slideId: string | null): SlideForChart => ({
    slideId,
    // `added` is false when the deck's count stayed short of the adds (no thunk), though the adds were committed: slides may be there.
    mayHaveAdded: slideId === null && (!!added || progress.committed),
  });
  try {
    // BEFORE the add, deliberately: a deck we cannot list is one whose new slide we could not name afterwards, and adding one anyway
    // would leave a blank slide behind. Retried once: this read is on the critical path, and one failed sync is a bad moment, not a
    // refusal.
    const listOnce = async (): Promise<string[] | undefined> => {
      // CAUGHT: `slideIds` throws on a failed sync, so `a ?? b` would never reach its second call.
      try {
        return await slideIds();
      } catch {
        return undefined;
      }
    };
    // The id is read from a fresh context by DIFFING the deck, not off the positional thunk inside the add's own `ppRun`: that
    // returns the add-time id, which is not durable until the slide settles (measured: `4123571152#123571113` against
    // `256#2587447327`, and passing it to `insertSceneIntoSlide` failed on the first batch with GeneralException at
    // `SlideCollection.getItem`). Diffed rather than read positionally because the position is not knowable from here and this host
    // has been seen to append elsewhere. Both listings go through `slideIds`, in its own context, so both sides are in the id space
    // `getItem` accepts. It refuses rather than guesses: a deck that will not list before the add (nothing is added then), one that
    // will not list after a second ask, and a diff whose newest slides cannot be proved new. A diff that is not exactly one slide
    // goes to `claimAppendedSlide`.
    const before = (await listOnce()) ?? (await listOnce());
    if (!before) return gave(null);
    const known = new Set(before);
    added = await ppRun(async (context) => {
      const thunks = await addSlides(context, 1, await blankLayoutTarget(context), progress);
      return thunks.length > 0;
    });
    if (!added) return gave(null);
    // The id is reported, not tested, and the caller resolves it to an INDEX: the id changes (`4123571153#123571113` at add time,
    // `256#2587447327` once settled, one slide under two names), and a probe that resolves only proves the host will answer about the
    // slide, not that it will accept a hundred shapes onto it. That worked at 16:9 (103 of 103 shapes onto a slide added seconds
    // earlier). At 4:3 the add reported landed=1 and the listing put the slide at index 7 of 8, yet `getItemAt(7)` threw
    // GeneralException and the next scenario saw a deck of 7: either the slide did not persist or the host will not hand it over yet,
    // and nothing here can tell which. A null return is handled: `insert-new-chart.ts` falls back to the slide the user was on.
    // Asked twice, like the listing before the add: a single failed sync is a bad moment, and treating it as a refusal would leave
    // a slide the add already put in the deck.
    const after = (await listOnce()) ?? (await listOnce());
    if (!after) {
      trace("host", "a slide was added for a chart but the deck would not list afterwards", {
        before: before.length,
      });
      return gave(null);
    }
    const fresh = after.filter((id) => !known.has(id));
    if (fresh.length === 1) return gave(fresh[0]);
    return gave(await claimAppendedSlide(before, after));
  } catch {
    return gave(null);
  }
}

/**
 * The slide `addSlideForChart` hands back when the id diff names more than one new id, and the cleanup that goes with claiming it.
 * Two host behaviours put more than one id in the diff, and they need opposite handling of what is left over:
 *
 *   the deck grew by ONE, two ids are new   appending renumbered an existing slide: one slide landed, nothing to take back
 *   the deck grew by TWO or more            one `add()` landed several slides (measured: every `scratch slide landed but could not
 *                                           be named` event had `after - before === 2`): all but the one we use are taken back
 *                                           out, each one a fresh read has shown to hold no shapes
 *
 * `slides.add()` APPENDS, so the slides the add made are the last `grew` of the deck, and every one of those ids must be absent from
 * the listing taken before the add. A tail holding a slide the deck already had means the add did not land where an add lands: this
 * refuses, names nothing and deletes nothing, since a user's slide removed is worse than a blank one left behind (`addScratchSlide`
 * makes the same claim on the same evidence).
 *
 * Absence from the listing proves the slide is new to the listing, not that the add made it: a co-author's slide, or the user
 * duplicating the last slide mid-add, lands BEFORE the appended one and passes both tests. A slide the add made is BLANK, so blank is
 * the extra test, asked of the deck now: an extra whose shape count does not read back as zero is left where it is and traced. That
 * also leaves a blank behind on a deck with no blank layout, where the add inherits placeholders; a blank slide in a finished deck
 * is the cheaper mistake.
 *
 * The FIRST blank new slide is the one used: the add was made at the end, so ours is first, and one someone appends just after is
 * theirs. The others go through `deleteSlideById`, which re-reads the deck and matches the id before it deletes by position. When one
 * will not go the chart is still put on its own slide, and the leftover is traced.
 */
async function claimAppendedSlide(before: string[], after: string[]): Promise<string | null> {
  const known = new Set(before);
  const grew = after.length - before.length;
  const added = grew >= 1 ? after.slice(-grew) : [];
  if (!added.length || added.some((id) => known.has(id))) {
    trace("host", "the deck's newest slides could not be attributed to the add made for a chart", {
      before: before.length,
      after: after.length,
      grew,
    });
    return null;
  }
  // ONE read for all of them, in a context of its own and taken now — after the add and its listing, so it is the deck's answer about
  // these slides at the moment of claiming and deleting them. `countSlideShapesOnce` leaves an id it could not read out of the map,
  // which is not zero: only a count that reads back as exactly 0 clears a slide for claiming or deletion. A lone new slide needs no read.
  const counts = added.length > 1 ? await countSlideShapesOnce(added) : new Map<string, number>([[added[0], 0]]);
  // The FIRST blank one: the add was made at the end of the listing taken before it, so ours is the first new slide, and a slide
  // someone appended just after ours (the last of the new ones) is theirs. One that holds something is never claimed.
  const claimed = added.find((id) => counts.get(id) === 0);
  if (claimed === undefined) {
    trace("host", "none of the deck's newest slides is shown to be the blank one the add made for a chart", {
      before: before.length,
      after: after.length,
      grew,
    });
    return null;
  }
  const extras = added.filter((id) => id !== claimed);
  const stuck: string[] = [];
  const kept: string[] = [];
  // Highest first, so taking one out cannot move the position of another still
  // to go.
  for (const id of [...extras].reverse()) {
    if (counts.get(id) !== 0) {
      kept.push(id);
      trace("host", "left a new-looking slide in the deck: it is not shown to be blank", {
        slideId: id,
        shapes: counts.get(id) ?? "unreadable",
      });
      continue;
    }
    if (!(await deleteSlideById(id))) stuck.push(id);
  }
  // A different line from `addScratchSlide`'s "claimed the appended slide though the id list churned": this one is a slide for a
  // chart, not a probe's scratch.
  trace("host", "claimed the appended slide for a chart though the id diff named several", {
    before: before.length,
    after: after.length,
    landed: grew,
    removed: extras.length - stuck.length - kept.length,
    leftBehind: stuck.length,
    notBlank: kept.length,
  });
  return claimed;
}

/**
 * Append one agenda slide per chapter, each highlighting its own chapter (think-cell's agenda). Slides land at the END of the deck:
 * slides.add has no insert-at-position (AddSlideOptions.index is preview-only) and repositioning needs Slide.index (1.8), so they stay
 * appended. Requires PowerPointApi 1.3 (slides.add).
 *
 * Returns the positions (0-based, in chapter order) of the slides that hold fewer shapes than were drawn on them.
 */
export async function insertAgendaSlides(scenes: Scene[]): Promise<number[]> {
  // The ids of the slides THIS run's adds created — and only those are ever taken back.
  const made: MadeSlides = { ids: [], unattributed: 0, listed: [], slides: [], held: [] };
  try {
    return await drawAgendaSlides(scenes, made);
  } catch (e) {
    const err = (e as { ownSlideVanished?: boolean } | null)?.ownSlideVanished
      ? Object.assign(new Error(say("A slide of the agenda was deleted while it was being inserted.")), {
          cause: e,
          ownSlideVanished: true,
        })
      : e;
    await takeBackAgendaSlides(err, made);
    throw err;
  }
}

/** What an agenda run knows it created: the ids, and how many new slides it could not put a name to. */
interface MadeSlides {
  ids: string[];
  unattributed: number;
  /** The deck as listed once they were in it: where each of `ids` is followed from. */
  listed: string[];
  /** The slides themselves, each followed by its name through the draws (`followSlide`); empty until they are confirmed. */
  slides: SlideThunk[];
  /** What each of `slides` held before anything was drawn on it (the placeholders it came with), read in the sync that confirms it. */
  held: (number | undefined)[];
}

/** The new slides' ids as the deck lists them now: the host may have renamed one since it was added. */
const agendaIds = (made: MadeSlides): string[] => made.ids.map((id, i) => made.slides[i]?.slideName?.() ?? id);

/**
 * Add ALL the agenda slides in one `addSlides`, and record which new slides are this run's.
 *
 * The attribution is a deck diff taken once: the listing before the add and the listing after it. EXACTLY as many new ids as the add
 * landed are this run's; any other number (a co-author's slide appeared between the two listings, or the host dropped adds under a
 * co-author's) names nothing: those slides are counted `unattributed`, are neither drawn on nor taken back, and the error says so.
 * The thunks `addSlides` hands back are positions, and a position can resolve to a co-author's slide (one appended between its count
 * and its add, or added ahead of the agenda while it is drawn). So the draws go through the NEW IDS, each followed by name as a chart's
 * slide is, and start only after each is shown to be where the listing has it. An add whose sync was refused or timed
 * out may have landed anyway: the deck is listed again either way, and what appeared is named in the error and left in place.
 */
async function addAgendaSlides(
  context: PowerPoint.RequestContext,
  count: number,
  layout: { layoutId: string; slideMasterId: string } | undefined,
  made: MadeSlides,
): Promise<void> {
  const pre = await listDeckTwice();
  let landed: number | undefined;
  const progress = { committed: false };
  try {
    landed = (await addSlides(context, count, layout, progress)).length;
  } finally {
    const post = await listDeckWith(pre, landed ?? 0);
    await attributeAgendaAdd(made, { pre, post, expected: landed ?? count, committed: progress.committed });
  }
  if (made.unattributed) {
    throw new Error(
      say(
        "PowerPoint's slide list changed while the agenda slides were being added (another editor?), so they could not be told apart from the slides that appeared; none was drawn on.",
      ),
    );
  }
  await confirmAgendaSlides(context, made);
}

/**
 * Put the new ids of one add into `made`: this run's only when exactly as many appeared as landed.
 *
 * An add whose sync was refused may have landed anyway (the host answers late or not at all), and a
 * retry would double what stayed. Exactly as many new slides as were asked for, each READ BACK AS
 * BLANK (a slide the add made has not been drawn on, and a co-author's has shapes), are taken to be
 * the add's; anything else is counted unattributed and left. RESIDUAL: a co-author's blank slide
 * appended while an add of exactly one slide was refused is taken for the add's.
 */
async function attributeAgendaAdd(
  made: MadeSlides,
  seen: { pre: string[] | undefined; post: string[] | undefined; expected: number; committed: boolean },
): Promise<void> {
  const { pre, post, expected, committed } = seen;
  if (!pre || !post) {
    made.unattributed += expected;
    return;
  }
  const known = new Set(pre);
  const fresh = post.filter((id) => !known.has(id));
  made.listed = post;
  // How many an add that answered made is known, whatever the listing shows; of a refused one only the listing tells.
  if (fresh.length !== expected) made.unattributed += committed ? expected : fresh.length;
  else if (committed || (await allBlank(fresh))) pushAll(made.ids, fresh);
  else made.unattributed += fresh.length;
}

/** The deck's slide ids, asked again once when the first read fails: one refused sync is a bad moment, and a missing listing leaves the add unattributed. */
async function listDeckTwice(): Promise<string[] | undefined> {
  return (await slideIds().catch(() => undefined)) ?? (await slideIds().catch(() => undefined));
}

/** The listing after an add that `landed` so many slides: it can lag them, so it is waited for as a chart's own new slide is. */
function listDeckWith(pre: string[] | undefined, landed: number): Promise<string[] | undefined> {
  const known = new Set(pre);
  return askUntil(listDeckTwice, (ids) => !pre || !ids || ids.filter((id) => !known.has(id)).length >= landed);
}

/** True when every slide reads back with no shapes; a slide the host would not read is not shown to be blank. */
async function allBlank(ids: string[]): Promise<boolean> {
  const counts = await countSlideShapesOnce(ids);
  return ids.every((id) => counts.get(id) === 0);
}

/** Follow each new slide by its id, and throw unless each is where the listing had it: a position can be a co-author's slide. */
async function confirmAgendaSlides(context: PowerPoint.RequestContext, made: MadeSlides): Promise<void> {
  const { ids, listed } = made;
  const thunks = ids.map((id) => followSlide(context, id, listed.indexOf(id), listed));
  // The shape count rides the same sync: what the slide holds BEFORE the draw is what `incompleteAgendaSlides` must not count as drawn.
  const slides = thunks.map((thunk) => {
    const slide = thunk();
    slide.load("id");
    return { slide, held: slide.shapes.getCount() };
  });
  await boundedSync(context, "checking the agenda's slides", READBACK_TIMEOUT_MS);
  if (slides.some(({ slide }, i) => loadedValue(() => slide.id) !== ids[i])) {
    throw new Error(
      say(
        "PowerPoint's slide positions moved while the agenda slides were being added (another editor?); none was drawn on.",
      ),
    );
  }
  made.slides = thunks;
  made.held = slides.map(({ held }) => loadedValue(() => held.value));
}

async function drawAgendaSlides(scenes: Scene[], made: MadeSlides): Promise<number[]> {
  const drawn: number[] = [];
  await ppRun(async (context) => {
    const layout = await blankLayoutTarget(context);
    await addAgendaSlides(context, scenes.length, layout, made);
    const thunks = made.slides;
    // Batched like every other render, at the one `SHAPES_PER_SYNC`: a slide's
    // worth of shapes in one sync is what the host refuses, off-screen or not.
    for (let i = 0; i < scenes.length; i++) {
      // Only an add that LANDED has a slide here, because PowerPoint on the web
      // drops `slides.add()` under load; a missing one is the host's refusal, said as such
      // rather than as "getSlide is not a function" from inside the draw.
      if (!thunks[i]) {
        throw new Error(
          say("PowerPoint added {added} of {n} agenda slides — the host dropped the rest and every retry.", {
            added: thunks.length,
            n: scenes.length,
          }),
        );
      }
      const shapes = await renderShapesChunked(context, thunks[i], scenes[i], {
        left: 0,
        top: 0,
        group: false,
        tagData: undefined,
      });
      drawn.push(shapes.length);
    }
  });
  // Ungrouped and untagged, so nothing else checks that a batch the host answered also landed.
  return incompleteAgendaSlides(agendaIds(made), drawn, made.held);
}

/**
 * Take back the agenda slides this run created when an insert is refused, and say so when some stay.
 *
 * ONLY the ids `addAgendaSlides` recorded as this run's own are deleted — a slide the user
 * or a co-author added meanwhile, at the end or in the middle of the deck, is never touched, and a
 * slide whose origin is not shown is left. Each goes through `deleteSlideById`, which re-reads the
 * deck and matches the id first. What stays is said in the error the pane prints, as
 * `sweepFailedDraw` does for shapes: "Failed: ..." alone reads as a clean failure, and a retry
 * would double the slides.
 */
async function takeBackAgendaSlides(err: unknown, made: MadeSlides): Promise<void> {
  let stuck: string[] = [];
  // Highest first, so taking one out cannot move the position of another still to go.
  for (const id of agendaIds(made).reverse()) if (!(await deleteSlideById(id))) stuck.push(id);
  // A listing without one of them is what ended the draws: that one is not in the deck, and no slide to look for.
  if (stuck.length && (err as { ownSlideVanished?: boolean } | null)?.ownSlideVanished) {
    const listed = await slideIds().catch(() => undefined);
    if (listed) stuck = stuck.filter((id) => listed.includes(id));
  }
  trace("insert", "took back the slides a refused agenda insert had added", {
    added: made.ids.length,
    stuck: stuck.length,
    unattributed: made.unattributed,
  });
  // The Stop note prints this, not the message below.
  noteAgendaSlides(err, { added: made.ids.length, stuck: stuck.length, unattributed: made.unattributed });
  if (stuck.length)
    appendToError(
      err,
      sayCount(
        stuck.length,
        "1 slide was already added to the deck and may still be there: check the deck.",
        "{n} slides were already added to the deck and may still be there: check the deck.",
      ),
    );
  if (made.unattributed)
    appendToError(
      err,
      sayCount(
        made.unattributed,
        "Up to 1 agenda slide was already added to the deck and could not be told apart from the user's own, so it was left in place.",
        "Up to {n} agenda slides were already added to the deck and could not be told apart from the user's own, so they were left in place.",
      ),
    );
}

/** Add a sentence to the error the pane will print; a frozen or non-object error is left as it is. */
function appendToError(err: unknown, sentence: string): void {
  if (!err || typeof err !== "object") return;
  const e = err as { message?: unknown };
  try {
    e.message = joinSentences(String(e.message ?? ""), sentence);
  } catch {
    /* a frozen error: the trace is all that says so */
  }
}

/** What a refused picture left on the slide, as fields of an Insert's answer (`pictureLeftover`); nothing when none was refused. */
function pictureLeftOf(drawn: PowerPoint.Shape[], before: Set<string> | undefined): Partial<EditTarget> {
  const left = pictureLeftover(drawn, before && listingWasWhole(before) === true ? before : undefined);
  if (left === "unknown") return { pictureLeftUnknown: true };
  return left ? { pictureLeft: left } : {};
}

/** What a failed draw's note says when the sweep found nothing of it on the slide, in the words of its "may remain" sentences. */
const NOTHING_LEFT = "No shape from the failed draw remains on the slide.";

/**
 * Take the shapes a refused draw committed off the slide, and say so when some stay.
 *
 * Only the batches that COMMITTED have an id (`load("id")` resolves on a batch's own sync); the
 * one the host refused was never created. A sweep that cannot finish, or a slide whose id is
 * unknown, leaves the partial chart where it is, and the error the pane prints says that, because
 * "Failed: …" alone reads as a clean failure.
 */
async function sweepFailedDraw(
  err: unknown,
  slideId: string | undefined,
  drawn: PowerPoint.Shape[],
  before: Set<string> | undefined,
): Promise<void> {
  // The ids the batches read back, and the slide's own listing against what it held before the
  // draw: a host that committed shapes and would not name them still leaves them findable.
  const { ids, unidentified, fresh } = await identifyDrawDebris(slideId, before, drawn);
  if (!ids.length && !unidentified) {
    // The slide's listing, read after the failure and proven whole, holds nothing the draw added: said, because a note that ends
    // "Failed: ..." without it leaves the user to look.
    if (fresh?.whole) appendToError(err, say(NOTHING_LEFT));
    return;
  }
  const report = { unconfirmed: 0 };
  const swept = ids.length && slideId ? await deleteShapesById(slideId, ids, report) : 0;
  trace("insert", "swept the shapes a refused draw had committed", {
    drawn: ids.length,
    swept,
    unconfirmed: report.unconfirmed,
    unidentified,
  });
  if (swept + report.unconfirmed < ids.length)
    appendToError(
      err,
      say("The partly drawn chart remains on the slide ({left} of its shapes could not be removed).", {
        left: ids.length - swept - report.unconfirmed,
      }),
    );
  if (report.unconfirmed)
    appendToError(
      err,
      sayCount(
        report.unconfirmed,
        "Up to 1 shape from the failed draw may remain on the slide (PowerPoint did not confirm it was removed).",
        "Up to {n} shapes from the failed draw may remain on the slide (PowerPoint did not confirm they were removed).",
      ),
    );
  if (swept === ids.length && !report.unconfirmed && !unidentified && fresh?.whole)
    appendToError(err, say(NOTHING_LEFT));
  if (unidentified)
    appendToError(
      err,
      sayCount(
        unidentified,
        "Up to 1 shape from the failed draw remains on the slide (it could not be identified, so it was not removed).",
        "Up to {n} shapes from the failed draw remain on the slide (they could not be identified, so they were not removed).",
      ),
    );
}
