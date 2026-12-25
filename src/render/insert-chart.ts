/**
 * Inserting a chart's scene onto a slide, and onto a fresh slide of its own.
 *
 * A success means the slide holds the chart asked for, and every caveat says what was left: a chart the host would not
 * tag (`lost`), one whose list of parts was not saved (`partsUnlisted`), one whose group holds only the shapes the host
 * named (`looseShapes`), and a failed draw's debris, which a listing that shows less than the draw committed cannot
 * clear (`draw-debris.ts`).
 */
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
import { listUntilHeld, noteChartWentToTheSelectedSlide } from "./own-slide";
import { unwinding } from "./view-settle";
import { afterSettle } from "./update-answer";
import { deleteShapesById } from "./shape-sweep";
import { assertDrawable } from "./scene-limit";
import { identifyDrawDebris, pictureLeftover, slideShapeIds } from "./draw-debris";
import { HOST_STALLED_HELP, isTimeout, joinSentences } from "./host-deadline";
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
  noteUnnamedInsert("tagged");
  noteUnnamedInsertLeft({});
  notePictureRefused(false);
  try {
    return await traceAbout(drawKey(), () => insertSceneIntoSlideInner(scene, opts, onPhase));
  } catch (err) {
    /**
     * THE OFFER FALLS BACK RATHER THAN FAILING, when the slide it was given
     * has stopped existing.
     *
     * `offerOwnSlide` ships: the pane offers "put it on a slide of its own"
     * for a big chart, adds a slide, and passes that id here. At 4:3 that
     * slide is added, listed, listed AGAIN by the index resolution — and is
     * gone by the next sync of the same context, before one shape is issued.
     * Round 371 measured it twice; `askWhatTheDeckStillHolds` is what asks.
     *
     * What a user got for accepting the offer was `GeneralException` and, on
     * roughly half of those runs, a dead PowerPoint tab — that scenario sits
     * at 500 deaths per 1000 runs, the worst number in the suite. What they
     * get now is the chart, on the slide they were already looking at.
     *
     * NOT A REPAIR OF THE HOST BUG, and it must not be read as one. The slide
     * still vanishes and nobody knows why; this only stops the product dying
     * of it. The mechanism is open in `docs/BACKLOG.md` — and notably NOT the
     * documented server-side lost edit, which appears in zero steps of round
     * 371.
     *
     * ONE RETRY, STRUCTURALLY. The retry carries no `slideId`, so `index`
     * stays -1, so nothing can set the flag again and there is no second pass
     * to guard against. The EditTarget it returns names the slide actually
     * drawn on, which is what lets the pane tell the truth about where the
     * chart went.
     */
    if (!opts.slideId || !(err as { ownSlideVanished?: boolean } | null)?.ownSlideVanished) throw err;
    trace("insert", "the slide added for this chart is gone — drawing on the visible slide instead", {
      slideId: opts.slideId,
      nodes: scene.nodes.length,
    });
    return traceAbout(drawKey(), () => insertSceneIntoSlideInner(scene, { ...opts, slideId: undefined }, onPhase));
  }
}

/** What the config write says about the chart: not written (`no-config`), or written on an anchor whose grouping nobody answered (`unknown-shape`, see `group-tag.ts`). */
function configLostOf(tagged: { tagged?: boolean; groupUnconfirmed?: true } | undefined) {
  if (!tagged?.tagged) return { lost: "no-config" as const };
  return tagged.groupUnconfirmed ? { lost: "unknown-shape" as const } : {};
}
async function insertSceneIntoSlideInner(
  scene: Scene,
  opts: InsertOptions = {},
  onPhase?: (phase: InsertPhase, detail?: string) => void,
): Promise<EditTarget | null> {
  // Stamp what this draw produces, so the chart's next update can diff against
  // the scene actually on the slide rather than against whatever the stored
  // config renders to by then. A caller that set its own wins.
  opts = { sceneTag: sceneFingerprint(scene), ...opts };
  onPhase?.("context");
  // Filled inside the run, acted on after it — a chart whose config tag the
  // drawing context could not write is settled and tagged from a fresh one.
  // See `settleAndTagChart`: on PowerPoint web this is the difference between
  // an inserted chart and a re-editable one.
  const untagged: { key: string; slideId: string; tagData: string; shapeId?: string }[] = [];
  // Charts whose config add the drawing context accepted and only its readback failed: not refused (see `afterSettle`).
  const unconfirmed = new Set<string>();
  const inserted = await ppRun(async (context) => {
    // Held for the whole draw, and that is a KNOWN, UNFIXED risk when the
    // caller names a freshly-added slide.
    //
    // A per-batch thunk was tried here and reverted, because on this path it is
    // worse than what it fixes. `groupAndTagAll` re-reads the slide's shape
    // collection through this same thunk one sync before it groups, and a shape
    // proxy carries its parent's object path — so handing out a fresh handle
    // per batch makes every re-read member an orphan by grouping time. Measured
    // on a 40-shape chart inserted onto a freshly-added slide: the chart landed
    // ungrouped with no CHART_PARTS_TAG, and the next edit left the old chart's
    // 39 shapes orphaned under the new one — 41 shapes became 79. Nothing in
    // the suite asserts grouping or parts on this path, which is how 2016 tests
    // passed over it.
    //
    // WHAT THIS COMMENT SAID FOR THREE WEEKS WAS WRONG, and the correction is
    // the reason the slow-insert offer works at all.
    //
    // It said: `shape-add-fresh-getitem-slide` answers `threw` on this host, so
    // a freshly-added slide "does not work, by any route", and no caller passes
    // one. Both halves are now false. `addSlideForChart` passes exactly such an
    // id on every accepted slow-insert offer, and the probe answers `yes`.
    //
    // The archive says when it changed and why. Over 269 rounds the answer was
    // `threw` 227 times and `yes` 41. The boundary is 77f9ca4, OUR commit, which
    // stopped the probe holding the id `slides.add()` hands back and made it
    // re-read the slide's id positionally after the add settled. The two are
    // different id spaces, not near-misses: `4123571114#123571113` at add time,
    // `256#2587447327` a moment later for the same slide. The old answer was
    // never a fact about `getItem`; it was a fact about a stale id.
    //
    // **"EVERY `threw` IS ROUND 253 OR EARLIER" WAS FALSE THE DAY IT WAS
    // WRITTEN — corrected 2026-09-10.** Not stale, wrong: it entered at
    // `f769521` on 2026-08-29, and rounds **263 and 280** had already answered
    // `threw` by then, inside the same 269 files the sentence counts over. A
    // first draft of this correction said "was true when written and is false
    // now", which is decay-framing applied to an error and is the more
    // comfortable of the two readings. It is not the true one.
    //
    // Counted over all 429 round files: pre-254 is `threw` 225 / `yes` 4;
    // post-254 is `yes` 159, **`threw` 34**, silent 3, no-scratch 4. The latest
    // `threw` is **round 453, the newest file in the archive**. So the boundary
    // is a strong shift, not a wall, and this paragraph is the argument the
    // slow-insert offer rests on — which makes the difference load-bearing
    // rather than cosmetic. (The retained "227 + 41" above omits 1 `silent`.)
    //
    // WHAT SURVIVES THE CORRECTION, and it is the part that matters: the RULE
    // below is not damaged, because `addSlideForChart` does not take the route
    // the probe takes. The probe asks on a scratch slide it has just bought.
    //
    // BUT NOT FOR THE REASON THE PARAGRAPH BELOW GIVES, and a first draft of
    // this correction repeated that reason instead of checking it. It says
    // `addSlideForChart` "reads the id off a positional handle". It does not:
    // it DISCARDS the positional thunk and recovers the id by diffing
    // `slideIds()` across the add, in its own context — its docstring says so in
    // capitals, "DIFFED RATHER THAN RE-READ POSITIONALLY, because the position
    // is not knowable from here". The conclusion is if anything stronger that
    // way, since both sides of the diff are in the id space `getItem` accepts,
    // but the stated mechanism was not the code.
    //
    // The 34 are consistent with a slide that had not settled when it was asked.
    // **That is a reconstruction, not a measurement** — nobody has stratified
    // those 34 by settle state — so treat the rule as supported by
    // `addSlideForChart`'s deck diff and by the offer working in production, NOT
    // by the sentence above it.
    //
    // So the rule is: **a new slide's id is not durable until the slide
    // settles, and is durable afterwards.** `addSlideForChart` is built on that
    // and nothing else — it goes through `addSlides`, which does not return
    // until a FRESH context has confirmed the deck grew, then reads the id off
    // a positional handle. Any future caller that wants a fresh slide must do
    // the same; passing the add-time id is what fails, and it fails silently,
    // because `getItem` returns a proxy synchronously and the GeneralException
    // does not arrive until this draw's first sync.
    //
    // The hold below stays for the reason in the paragraph above it — the
    // per-batch thunk orphans grouping — not for this one.
    /**
     * A NAMED SLIDE IS TARGETED BY INDEX, AND THE ARCHIVE SAID SO FOR 342 ROUNDS.
     *
     * Two probes exist to answer exactly this, and `shape-add-positional-slide-proxy`
     * states the conclusion in its own comment: "If by-index works where by-id
     * does not, the id is what this host will not take, and every write path
     * that names a freshly-added slide by id needs an index instead."
     *
     * It does, and we were the write path. Paired over the 318 rounds where
     * both probes answered cleanly:
     *
     *     by-id THREW while by-index WORKED   198   (62%)
     *     both worked                         104
     *     both threw                           13
     *     by-index threw while by-id worked     3   (0.9%)
     *
     * A 66:1 ratio. And `shape-add-held-slide-proxy-again` — a proxy re-used
     * across syncs, which is precisely what the hold below does — THREW in 313
     * of 342. So the old path did both of the things this host refuses: named a
     * fresh slide by id, then held that one proxy for every batch of the draw.
     *
     * WHAT IT COST: `offerOwnSlide` ships. A user accepting "put it on a slide
     * of its own" got GeneralException at `SlideCollection.getItem` on the
     * FIRST batch — an error and an empty slide. Four attempts to VALIDATE the
     * id were each ruled out by a real round; none of them asked whether we
     * should be using one.
     *
     * The listing is where the id resolves. `getItem` refuses it and
     * `items.findIndex` finds it, which is the same route the probe takes.
     * Costs one sync on a path the user explicitly asked for.
     *
     * The thunk RE-ACQUIRES on every call rather than closing over a proxy,
     * which is what `renderShapesChunked` asks of a thunk in the first place.
     */
    let index = -1;
    // The deck ANSWERED, every id in the answer was readable, and the id is not
    // among them: the slide is not in the deck. Not the same as `index === -1`,
    // which is also what an unanswered listing or one with unreadable ids
    // leaves — see where it is used. (`slideIds` holds its listings to the same
    // bar for the same reason: an id nobody could read is not an absent one.)
    let notInTheDeck = false;
    if (opts.slideId) {
      // A slide the add reported is waited for: the deck's listing lags the add (live 2026-12-23, trace i1).
      const listed = await listUntilHeld(context, opts.slideId);
      ({ index, notInTheDeck } = listed);
      trace("insert", "resolved the target slide to an index", { slideId: opts.slideId, index });
      if (notInTheDeck) {
        trace("insert", "the slide named for this chart is not in the deck — drawing on the selected slide", {
          slideId: opts.slideId,
          deckSlides: listed.slides,
        });
        noteChartWentToTheSelectedSlide(opts.slideId);
      }
    }
    /**
     * BOTH come from the index once it resolves, and the first draft got this
     * half wrong in a way the suite caught in one run.
     *
     * It passed `undefined` here, so `getTargetSlide` fell through to the
     * SELECTED slide: the thunk drew on the right slide while `slide.load("id")`
     * read the id of whichever slide the user happened to be looking at, and
     * THAT id went out on the `EditTarget`. The next update then hunted the
     * chart on the wrong slide. `edits a chart on a slide added in this
     * session` failed on precisely that.
     *
     * The thunk still RE-ACQUIRES on every call — the half that fixes the held
     * proxy — while this single handle exists only to carry the id out.
     */
    // AN ID THE LISTING DID NOT HOLD IS NOT HANDED TO `getTargetSlide`, whose
    // `getItem` returns a proxy on the real host and refuses a dead id at the
    // FIRST SYNC THAT USES IT — inside `renderShapesChunked`, long after the
    // fallback it was relied on for could have fired. The insert then threw (the
    // outer recovery cannot help: `reading` is only taken for `index >= 0`) where
    // `InsertOptions.slideId` promises the selected slide. Only the test fake
    // throws at the call, which is how the suite saw the fallback work. So when
    // the deck has just said the slide is absent, no id is passed and the
    // selected slide is the target. A listing that did NOT answer still gets the
    // id: there the slide may well be there, and the draw's own error is the
    // honest outcome if it is not.
    const slide =
      index >= 0
        ? context.presentation.slides.getItemAt(index)
        : getTargetSlide(context, notInTheDeck ? undefined : opts.slideId);
    slide.load("id");
    const getSlide: SlideThunk = index >= 0 ? () => context.presentation.slides.getItemAt(index) : () => slide;
    onPhase?.("queue", `${scene.nodes.length} nodes`);
    // Committed in batches: the whole scene in one sync is what a live canvas
    // will not take. Each batch reports, so progress here is measured, not
    // guessed — see renderShapesChunked.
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
      // Round 370's question, asked at the moment it matters. Costs nothing
      // unless the draw has already failed. See `askWhatTheDeckStillHolds`.
      const reading = index >= 0 ? await askWhatTheDeckStillHolds(opts.slideId, index) : "unreadable";
      /**
       * THE SLIDE IS GONE, SO THIS IS RECOVERABLE — and the caller is told by a
       * flag on the error rather than here, because retrying inside this
       * `ppRun` would nest a context inside a failed one.
       *
       * `gone` IS THE WHOLE GUARD, and the version shipped in `2414ceb` had a
       * second one that was both broken and unnecessary. It required that
       * nothing had been committed, counted from the `onBatch` callback — whose
       * first argument is named `sending` and is reported BEFORE the sync, by
       * deliberate design ("the sync is where a bad host stops answering, so
       * this is the number that has to be on screen WHILE we wait"). On the
       * host that number was 10 before the first batch failed, so the guard
       * never held and THE FALLBACK NEVER FIRED. Round 372 is the receipt: the
       * discriminator reads "gone" twice and there is not one fallback line in
       * its trace. The unit tests passed because the fake fails earlier —
       * synchronously, at `getSlide()`, before a shape is queued — so it
       * reported 0 where the host reports 10. A fake that cannot fail the way
       * the real thing fails, again.
       *
       * Switching it to the `sink` would have repeated the mistake: `sink` IS
       * the accumulator (`const created = sink ?? []`) and fills at QUEUE time,
       * not on commit.
       *
       * And no such guard is needed. It was there to prevent a double-draw —
       * re-running a scene whose first batches had already landed. But shapes
       * live on a slide, and this branch is only reached when that slide is
       * GONE: whatever had landed went with it. There is nothing left to draw
       * twice. The double-draw risk exists only while the slide SURVIVES, which
       * is exactly what `reading !== "gone"` already excludes.
       *
       * ONLY IF "GONE" MEANS THE SLIDE IS MISSING. It once meant "the index is
       * past the end of the deck", and a slide that survived an earlier slide's
       * deletion satisfied that while still holding its committed batches — the
       * premise above was false for it and the chart was drawn twice. The
       * classifier now asks the listing for the id first; see
       * `askWhatTheDeckStillHolds`.
       */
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
        await unwinding(() => sweepFailedDraw(err, loadedValue(() => slide.id) ?? opts.slideId, drawn, before));
        // Silence is not a clean failure: the host may have lost, or may yet apply, what it acknowledged. Said last.
        if (isTimeout(err)) appendToError(err, HOST_STALLED_HELP);
      }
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
          // Any chart that will be GROUPED, not just one that crossed a sync
          // boundary — this host refuses a creation proxy for addGroup whatever
          // its age. See `needsPreGroupRefresh`.
          refreshShapes: needsPreGroupRefresh(created, opts),
        },
      ]),
    );
    // ANSWERED IS NOT LANDED: a group the slide does not list is loose shapes (`new-chart-proof.ts`).
    const tagged = await insertedGroupOnTheSlide(answered, {
      slideId: loadedValue(() => slide.id),
      drawnIds: created.flatMap((sh) => loadedValue(() => sh.id) ?? []),
    });
    onPhase?.("done");
    // Hand back an edit target, so a caller that inserted as a RECOVERY (see
    // updateChartResilient) can keep the chart editable instead of telling the
    // user to go and find it.
    //
    // Null only when there is no id at all. It used to be null whenever the
    // host would not TAG the chart too — the comment here said so — and that
    // stopped being true when the `unresolved` re-read was added to
    // `groupAndTagAll`: an untagged chart now comes back with a perfectly good
    // shape id. Which left the caller no way to tell a re-editable chart from
    // one carrying no config, so it printed "Done." over both. `lost` is that
    // difference, carried rather than discarded.
    const t = tagged?.target;
    // The slide's own id, which the load at the top asked for. A host that did
    // not answer leaves nothing to re-open — the same answer as an untagged
    // chart, and better than an EditTarget naming a slide we cannot name.
    const slideId = loadedValue(() => slide.id);
    if (!t || typeof slideId !== "string") {
      // SAY WHICH CHART FELL OUT OF THE SETTLE QUEUE, AND WHY.
      //
      // A chart that reaches here is never pushed to `untagged`, so the settle
      // pass never sees it. Across 180 archived rounds, **25 rounds carry a
      // `tagging failed` line and no `settle pass:` line at all** — 27 charts
      // that failed tagging and got no repair attempt, and 26 of those rounds
      // still reported `scenario passed`. The silence is the whole problem:
      // `settleUntaggedCharts` traces unconditionally once it has anything to
      // do, so no line means nothing was queued, which is indistinguishable
      // from a settle that ran and failed.
      //
      // NOT REORDERED, and that was the tempting fix. The push needs BOTH
      // `t.id` and `slideId` — a settle re-opens the slide to find the shape —
      // so a chart missing either cannot be queued at all. The early return is
      // right; its silence was not.
      //
      // Which of the two is missing decides whether anything could be done:
      // no `t` is a chart with no identity, and there is nothing to settle; a
      // good `t` with an unreadable slide id is a chart we can name but not
      // place, which a deck-wide search could in principle still reach. The
      // archive cannot say which of those the 27 were, because nothing
      // recorded it. Now it does.
      // Null cannot say whether the chart on the slide carries its config, so the slide is asked and the
      // pane reads the answer. See `unnamed-insert.ts`.
      await explainUnnamedInsert({ target: t, slideId, tagged: tagged?.tagged, opts, before, drawn: created.length });
      // The shapes no group held are on the slide whether or not an id came back: said with the picture's leftover, from the same place.
      noteUnnamedInsertLeft({ ...pictureLeftOf(drawn, before), ...looseLeftOf(tagged) });
      return null;
    }
    if (!tagged?.tagged && opts.tagData) untagged.push({ key: t.id, slideId, tagData: opts.tagData, shapeId: t.id });
    if (!tagged?.tagged && tagged?.tagUnconfirmed) unconfirmed.add(t.id);
    // AN ID THIS HOST HAS AGREED TO NAME — see `namedShape`.
    //
    // Recorded only when the tag WROTE, because that is the evidence: the tag
    // went onto this shape through this id and the host accepted it. A chart
    // that lost its config proves nothing about whether its id is honoured.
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
  // A chart that is re-editable again must not still be reported as lost —
  // `lost: "no-config"` is what makes the pane tell the user their chart cannot
  // be re-opened. Decided from the settle's own committed sync, not from a
  // second readback: `settleAndTagChart` returns true only after its write
  // landed, which is the same bar `taggedOk` uses inside the drawing context.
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
 * For the slow-insert offer: adding to a loaded slide costs about 24s where a
 * new slide costs about 0.75s, so the pane offers to move the chart rather than
 * make the user wait. That offer is only honest if the slide it promises
 * actually arrives.
 *
 * THROUGH `addSlides`, NOT AROUND IT, and that is the whole reason this exists
 * as a function rather than a `slides.add()` at the call site. This host DROPS
 * add() calls: `addSlides` retries `MAX_ADD_RETRY_ROUNDS` times, re-reads the
 * count from a fresh context, and returns thunks only for slides that really
 * landed — plus it books the shortfall into `lastAddsLost` so a lost slide is
 * counted rather than merely absent. A hand-rolled add here would silently put
 * a chart nowhere and report success, which is worse than the slow insert it
 * was trying to avoid.
 *
 * `null` on every failure — a dropped add, a slide that will not name itself, a
 * throw — because the caller's fallback is to insert where the user originally
 * asked. Losing the offer is a nuisance; losing the chart is not acceptable.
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
    /**
     * BEFORE the add, deliberately: a deck we cannot list is a deck whose new
     * slide we could not name afterwards, and adding one anyway would leave a
     * blank slide nobody asked for behind.
     *
     * RETRIED ONCE, because this read is now on the critical path and a single
     * failed sync is a bad moment rather than a refusal — `addSlides` has
     * recovered exactly that inside the add since it was written, and moving a
     * read in front of it must not quietly make the whole offer less tolerant
     * than it was. One retry, no new machinery; a host that refuses twice is
     * making a statement.
     */
    const listOnce = async (): Promise<string[] | undefined> => {
      // CAUGHT, not just null-coalesced. `slideIds` does not swallow a failed
      // sync — it throws — so `(await slideIds()) ?? (await slideIds())` never
      // reaches its second call and the retry above was decorative. Caught by a
      // test that had been passing for the wrong reason before this line.
      try {
        return await slideIds();
      } catch {
        return undefined;
      }
    };
    /**
     * THE ID IS READ FROM A FRESH CONTEXT, BY DIFFING THE DECK — and the version
     * before this one returned an id no caller could use.
     *
     * It took a positional thunk (correct) and then read `.id` off it INSIDE the
     * same `ppRun` that issued the add, after one sync. That returns the
     * ADD-TIME id, and the rule this file states 350 lines above `getTargetSlide`
     * is exactly that a new slide's id is not durable until the slide settles.
     * The two spaces are not near-misses: `4123571152#123571113` at add time
     * against `256#2587447327` once settled.
     *
     * WHAT IT COST. Every caller passing that id into `insertSceneIntoSlide`
     * fails on its FIRST batch with `GeneralException` at
     * `SlideCollection.getItem`, and the crash records carry the statement
     * verbatim: `var slide = slides.getItem("4123571152#123571113");` while the
     * same rounds list deck ids as `256#109857222`. `stop a run mid-draw` has
     * failed on all six builds since it began using an added slide, and
     * `a big chart on a slide of its own` — written to isolate this, with no
     * stop involved — failed the same way on its first run.
     *
     * AND IT IS NOT ONLY THE HARNESS. `offerOwnSlide` ships: when a user accepts
     * "put it on a slide of its own", `insert-new-chart.ts` passes this id straight into the
     * same call. They get an error and an empty slide.
     *
     * DIFFED RATHER THAN RE-READ POSITIONALLY, because the position is not
     * knowable from here — `addSlides` does not say where it landed, and
     * assuming "the last one" would be a guess about a host that has been seen
     * to append elsewhere. Both listings go through `slideIds`, which runs in
     * its own context, so both sides of the diff are in the id space `getItem`
     * accepts. Two extra deck reads per add, on a path that already costs a
     * slide add and a settle.
     *
     * REFUSES RATHER THAN GUESSES when it has to: a deck that will not list
     * before the add (nothing is added at all, so no orphan is left), one that
     * will not list after even on a second ask, and a diff whose newest slides
     * cannot be proved new. Null is what the caller already handles — `insert-new-chart.ts`
     * says "Could not add a slide — inserting here instead."
     *
     * A DIFF THAT IS NOT EXACTLY ONE SLIDE USED TO BE A REFUSAL, FULL STOP, and
     * the slides it refused to name stayed in the deck. This host does both
     * things it can produce here: ONE `add()` lands TWO slides (every
     * `scratch slide landed but could not be named` event in the archive has
     * `after - before === 2`), and appending renumbers an existing slide so the
     * diff names two ids for a deck that grew by one. `addSlides` hands out a
     * thunk for the first and says `added`; this then returned null, and the
     * user who had accepted "put it on a slide of its own" got two blank slides
     * at the end of the deck, a message saying no slide could be added, and the
     * slow insert the offer exists to spare them. `claimAppendedSlide` owns what
     * happens instead.
     */
    const before = (await listOnce()) ?? (await listOnce());
    if (!before) return gave(null);
    const known = new Set(before);
    added = await ppRun(async (context) => {
      const thunks = await addSlides(context, 1, await blankLayoutTarget(context), progress);
      return thunks.length > 0;
    });
    if (!added) return gave(null);
    /**
     * THE ID IS REPORTED, NOT TESTED, AND THE CALLER RESOLVES IT TO AN INDEX.
     *
     * This comment used to open "THE ID IS TESTED, NOT TRUSTED, AND THAT IS THE
     * WHOLE FIX" and went on to describe a `getItemOrNullObject` probe, a
     * re-listing loop and a retry budget. `6438dd1` removed all of it and left
     * the prose, which is worse than no comment: it told a reader the returned
     * id had been validated. It has not been. What follows is one listing, one
     * diff, and the single fresh id.
     *
     * The probe was removed because it asked an EASIER question than its
     * caller. Four such fixes were tried and each was ruled out by a real
     * round: a fresh-context listing, a `getItemOrNullObject` probe, a
     * `getItem`+`load("id")` probe and a `getItem`+`shapes.getCount()` probe.
     * A probe that resolves proves the host will answer about the slide, not
     * that it will accept a hundred shapes onto it.
     *
     * So the id is returned as-is and `insertSceneIntoSlide` turns it into an
     * INDEX against the deck listing, because the id CHANGES:
     * `4123571153#123571113` at add time and `256#2587447327` once settled are
     * one slide under two names. That is what round 369 verified at 16:9 —
     * 103 of 103 shapes onto a slide added seconds earlier.
     *
     * AND IT IS NOT ENOUGH AT 4:3. Round 370: the add reports `landed=1`, the
     * listing puts the slide at index 7 of 8, `getItemAt(7)` throws
     * `GeneralException`, and the next scenario sees a deck of 7. Either the
     * slide did not persist or the host will not hand it over yet — the
     * evidence fits both, and nothing here can tell them apart. See
     * `docs/BACKLOG.md`, "The by-index fix works at 16:9 and cannot work at
     * 4:3", for the one measurement that would.
     *
     * A null here is handled: `insert-new-chart.ts` falls back to the slide the user was on.
     */
    // ASKED TWICE, like the listing before the add and for the same reason: a
    // single failed sync here is a bad moment, and the cost of treating it as a
    // refusal is not "no id" but a slide the add has already put in the deck.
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
 * The slide `addSlideForChart` hands back when the id diff names more than one
 * new id — and the cleanup that goes with claiming it.
 *
 * Two host behaviours put more than one id in the diff, and they need opposite
 * handling of what is left over:
 *
 *   the deck grew by ONE, two ids are new   appending renumbered an existing
 *                                           slide. One slide landed; nothing to
 *                                           take back.
 *   the deck grew by TWO or more            one `add()` landed several slides.
 *                                           All but the one we use are taken back
 *                                           out — each one a FRESH READ has shown
 *                                           to hold no shapes, and no other.
 *
 * `slides.add()` APPENDS, so the slides the add made are the last `grew` of the
 * deck. That is the whole basis, and it is checked rather than assumed: every
 * one of those trailing ids must be absent from the listing taken before the
 * add. A tail that contains a slide the deck already held means the add did not
 * land where an add lands, and this refuses — it names nothing and deletes
 * nothing, because the only thing worse than a blank slide left behind is a
 * slide of the user's removed. `addScratchSlide` makes the same claim on the
 * same evidence (`test/host-probe.test.ts` arms `addsAtFront` and
 * `renumbersOnAdd` together to prove the freshness half).
 *
 * "ABSENT FROM THE LISTING" PROVES THE SLIDE IS NEW TO THE LISTING, NOT THAT THE
 * ADD MADE IT, and this deleted on the first alone. A slide that appears between
 * the two listings — a co-author's, or the user duplicating the last slide while
 * the offer is mid-add — lands BEFORE the appended one and satisfies both tests,
 * so it was deleted with whatever it held (25 shapes, in the reproduction) and
 * the chart went on the slide behind it. Before `54bde3b` a diff that was not
 * exactly one slide deleted nothing. A slide the add made is BLANK — it is built
 * on the blank layout — so blank is the extra test, asked of the deck now rather
 * than assumed: an extra whose shape count does not read back as zero (it holds
 * shapes, or the host would not say) is left where it is and traced. That also
 * leaves a blank behind on a deck with no blank layout, where the add inherits
 * placeholders; a blank slide in a finished deck is the cheaper mistake.
 *
 * The FIRST blank one of the new slides is the one used: the add was made at the end, so ours is at the position it was made at, and a
 * slide someone appends just after is theirs (and is never claimed or deleted when it holds something). The others go through
 * `deleteSlideById`, which re-reads the deck and matches the id before it
 * deletes by position. When one will not go the chart is still put on its own
 * slide — what the user asked for — and the leftover is traced, because a
 * silent blank slide in a finished deck is the defect this repairs.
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
  // A different line from `addScratchSlide`'s "claimed the appended slide
  // though the id list churned": `poolIdChurn` counts that one, and these are a
  // different population (a slide for a chart, not a probe's scratch).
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
 * Append one agenda slide per chapter, each highlighting its own chapter
 * (think-cell's agenda). Slides land at the END of the deck: PowerPointApi's
 * slides.add has no insert-at-position (AddSlideOptions.index is preview-only),
 * and repositioning needs Slide.index (1.8) — so for now they stay appended, the
 * same as the demo deck. Requires PowerPointApi 1.3 (slides.add).
 *
 * Returns the positions (0-based, in chapter order) of the slides that hold fewer shapes than were drawn on them.
 */
export async function insertAgendaSlides(scenes: Scene[]): Promise<number[]> {
  // The ids of the slides THIS run's adds created — and only those are ever taken back.
  const made: MadeSlides = { ids: [], unattributed: 0 };
  try {
    return await drawAgendaSlides(scenes, made);
  } catch (err) {
    await takeBackAgendaSlides(err, made);
    throw err;
  }
}

/** What an agenda run knows it created: the ids, and how many new slides it could not put a name to. */
interface MadeSlides {
  ids: string[];
  unattributed: number;
  /** What each new slide held before anything was drawn on it (the placeholders it came with), read in the sync that confirms it. */
  held?: Map<string, number>;
}

/**
 * Add ALL the agenda slides in one `addSlides`, and record which new slides are this run's.
 *
 * One add instead of one per chapter (each per-chapter add cost two full deck listings, a count and
 * a verification: about nine syncs a chapter, so a 40-chapter agenda cost 363). The attribution is
 * the same deck diff, taken once: the listing before the add and the listing after it. EXACTLY as
 * many new ids as the add landed are this run's; any other number (a co-author's slide appeared
 * between the two listings, or the host dropped adds under a co-author's) names nothing: those
 * slides are counted `unattributed`, are neither drawn on nor taken back, and the error says so. The
 * thunks `addSlides` hands back are positions, and a position can resolve to a co-author's slide
 * (one appended between its count and its add), so a draw starts only after each thunk's id is
 * shown to be one of the new ids. An add whose sync was refused or timed out may have landed anyway:
 * the deck is listed again either way, and what appeared is named in the error and left in place.
 */
async function addAgendaSlides(
  context: PowerPoint.RequestContext,
  count: number,
  layout: { layoutId: string; slideMasterId: string } | undefined,
  made: MadeSlides,
): Promise<SlideThunk[]> {
  const pre = await listDeckTwice();
  let thunks: SlideThunk[] | undefined;
  const progress = { committed: false };
  try {
    thunks = await addSlides(context, count, layout, progress);
  } finally {
    const post = await listDeckTwice();
    await attributeAgendaAdd(made, { pre, post, expected: thunks?.length ?? count, committed: progress.committed });
  }
  if (made.unattributed) {
    throw new Error(
      "PowerPoint's slide list changed while the agenda slides were being added (another editor?), so they could not be told apart from the slides that appeared; none was drawn on.",
    );
  }
  made.held = new Map();
  await confirmAgendaThunks(context, thunks, made.ids, made.held);
  return thunks;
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
  if (fresh.length !== expected) made.unattributed += fresh.length;
  else if (committed || (await allBlank(fresh))) pushAll(made.ids, fresh);
  else made.unattributed += fresh.length;
}

/** The deck's slide ids, asked again once when the first read fails: one refused sync is a bad moment, and a missing listing leaves the add unattributed. */
async function listDeckTwice(): Promise<string[] | undefined> {
  return (await slideIds().catch(() => undefined)) ?? (await slideIds().catch(() => undefined));
}

/** True when every slide reads back with no shapes; a slide the host would not read is not shown to be blank. */
async function allBlank(ids: string[]): Promise<boolean> {
  const counts = await countSlideShapesOnce(ids);
  return ids.every((id) => counts.get(id) === 0);
}

/** Throw unless every thunk resolves to one of this add's new slides: a position can be a co-author's slide. */
async function confirmAgendaThunks(
  context: PowerPoint.RequestContext,
  thunks: SlideThunk[],
  ids: string[],
  held: Map<string, number>,
): Promise<void> {
  // The shape count rides the same sync: what the slide holds BEFORE the draw is what `incompleteAgendaSlides` must not count as drawn.
  const slides = thunks.map((thunk) => {
    const slide = thunk();
    slide.load("id");
    return { slide, held: slide.shapes.getCount() };
  });
  await context.sync();
  const own = new Set(ids);
  if (slides.some(({ slide }) => !own.has(String(loadedValue(() => slide.id))))) {
    throw new Error(
      "PowerPoint's slide positions moved while the agenda slides were being added (another editor?); none was drawn on.",
    );
  }
  for (const { slide, held: count } of slides) {
    const n = loadedValue(() => count.value);
    if (typeof n === "number") held.set(String(loadedValue(() => slide.id)), n);
  }
}

async function drawAgendaSlides(scenes: Scene[], made: MadeSlides): Promise<number[]> {
  const drawn: number[] = [];
  await ppRun(async (context) => {
    const layout = await blankLayoutTarget(context);
    const thunks = await addAgendaSlides(context, scenes.length, layout, made);
    // Batched like every other render, at the one `SHAPES_PER_SYNC`: a slide's
    // worth of shapes in one sync is what the host refuses, off-screen or not.
    for (let i = 0; i < scenes.length; i++) {
      // `addSlides` hands back a thunk only for an add that LANDED, because PowerPoint on the web
      // drops `slides.add()` under load; a missing thunk is the host's refusal, said as such
      // rather than as "getSlide is not a function" from inside the draw.
      if (!thunks[i]) {
        throw new Error(
          `PowerPoint added ${thunks.length} of ${scenes.length} agenda slides — the host dropped the rest and every retry.`,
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
  return incompleteAgendaSlides(made.ids, drawn, made.held);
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
  const stuck: string[] = [];
  // Highest first, so taking one out cannot move the position of another still to go.
  for (const id of [...made.ids].reverse()) if (!(await deleteSlideById(id))) stuck.push(id);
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
      `${stuck.length} ${stuck.length === 1 ? "slide was" : "slides were"} already added to the deck and could not be removed.`,
    );
  if (made.unattributed)
    appendToError(
      err,
      `Up to ${made.unattributed} agenda ${made.unattributed === 1 ? "slide" : "slides"} ${made.unattributed === 1 ? "was" : "were"} already added to the deck and could not be told apart from the user's own, so ${made.unattributed === 1 ? "it was" : "they were"} left in place.`,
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
    if (fresh?.whole) appendToError(err, NOTHING_LEFT);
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
      `The partly drawn chart remains on the slide (${ids.length - swept - report.unconfirmed} of its shapes could not be removed).`,
    );
  if (report.unconfirmed)
    appendToError(
      err,
      report.unconfirmed === 1
        ? "Up to 1 shape from the failed draw may remain on the slide (PowerPoint did not confirm it was removed)."
        : `Up to ${report.unconfirmed} shapes from the failed draw may remain on the slide (PowerPoint did not confirm they were removed).`,
    );
  if (swept === ids.length && !report.unconfirmed && !unidentified && fresh?.whole) appendToError(err, NOTHING_LEFT);
  if (unidentified)
    appendToError(
      err,
      unidentified === 1
        ? "Up to 1 shape from the failed draw remains on the slide (it could not be identified, so it was not removed)."
        : `Up to ${unidentified} shapes from the failed draw remain on the slide (they could not be identified, so they were not removed).`,
    );
}
