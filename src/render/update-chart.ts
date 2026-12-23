/**
 * Updating charts that are already on the deck: in place where it can, a redraw where it must.
 *
 * What a redraw leaves is said: shapes the host ignored the delete of (`oldNotRemoved`), the old chart's shapes that the
 * list named and the update could not prove its own or find (`leftKept`, `parts-list-kept.ts`), and the new chart's
 * shapes its group did not take (`looseShapes`). Nothing is deleted to make any of them come out. A redraw that FAILS after
 * its delete carries the same count on its wreckage (`UpdateWreckage.leftBehind`), for the pane to say beside "removed",
 * and the shapes of the delete the host ignored (`UpdateWreckage.oldNotRemoved`), so "removed" is not said over them.
 */
import { estimateOfficeShapes, type Scene } from "../core/scene";
import { trace, traceAbout, tracing } from "../core/trace";
import { hostAnswered, isLive, loadedValue, queueNullCheck } from "./office-proxy-read";
import { errorText } from "./office-error-text";
import { sceneFingerprint } from "../core/scene-diff";
import { hasUpdateAnswer, withoutUpdateAnswer } from "./render-types";
import type { EditTarget, InsertOptions, SlideThunk, UpdateAnswer, UpdatedTargets } from "./render-types";
import {
  drawKey,
  forgetShapesDrawnOn,
  hostFrictionCounts,
  replacedShapeCount,
  markMayNotMatch,
  markUntouched,
  slidesWithALostChart,
  untouchedOf,
} from "./run-state";
import { boundedSync, isTimeout } from "./host-deadline";
import { slideIdsListed } from "./slide-listed";
import { CHART_DRAW_TAG, CHART_TAG } from "./chart-tags";
import { readSceneTags, SCENE_FIRST_BATCH, sceneKeyOf } from "./scene-tags";
import { forgetNamedShape, rememberNamedShape } from "./named-shape";
import { forgetGroupReadRefusal, ppRun, step } from "./host-run";
import { slideShapeCounts } from "./deck-slides";
import { queueGroupMembers, queuePartReads } from "./group-members";
import { type Frame, frameOriginAt, withTrueAnchor } from "./frame-origin";
import { groupAndTagAll, type Grouping } from "./group-tag";
import { isStopRequested, throwIfStopped } from "./run-stop";
import { settleHalfWrite, type Reread, type Settled } from "./half-write";
import { unwinding } from "./view-settle";
import type { SeenOnTheSlide, WriteStarted } from "./shape-evidence";
import { chartShapesOf, keepResizedSize, tryInPlaceUpdate } from "./in-place";
import { drawnByEngine } from "./part-evidence";
import { partsNamedByAnotherChart } from "./parts-named";
import { judgeList } from "./list-fit";
import { tidyBindings, type AnchorRef } from "./anchor-binding";
import { ownAnchors } from "./anchor-proof";
import { assertDrawable } from "./scene-limit";
import {
  keepSettledPartsListed,
  listIsAnothers,
  LEFT_BEHIND_UNKNOWN,
  shapesKeptOnTheSlide,
  unlistedLoose,
  unlistedOldShapes,
} from "./parts-list-kept";
import {
  identifyDrawDebris,
  pictureLeftover,
  idsStillOnSlide,
  queueSlideShapeCount,
  queueSlideShapeIds,
  readSlideShapeIds,
  shapeCountOf,
} from "./draw-debris";
import { needsPreGroupRefresh, renderShapesChunked } from "./render-shapes";
import {
  freshSlideFacts,
  pauseMs,
  readUntilGone,
  readUntilNotMissing,
  settleTiming,
  slideFactsHere,
  type SlideFacts,
} from "./draw-first";
import { type ChartBox, drawnChartBox, settleUntaggedCharts } from "./settle";
import { ZOrderPlan } from "./z-order";

/**
 * Replace an existing SSF Charts group with a re-rendered scene, in place.
 *
 * `null` is a chart that is gone, or that nothing was done to. `answer.unconfirmed` is set, with `null`, when the host
 * could not be asked whether the chart is still there (`UpdatedTargets.unconfirmed`): it is not gone, and a caller that
 * says it is makes the person insert a duplicate. `answer.settingsGone` is set, with `null`, when the shape is there and holds no
 * settings (`UpdatedTargets.settingsGone`): the add-in cannot find the chart, and it may still be on the slide.
 */
export async function updateChartInSlide(
  scene: Scene,
  target: EditTarget,
  opts: InsertOptions = {},
  answer?: UpdateAnswer,
): Promise<EditTarget | null> {
  return traceAbout(drawKey(), () => updateChartInSlideInner(scene, target, opts, answer));
}

/**
 * The same label the draw path gets — see `drawKey`.
 *
 * An update that cannot map its nodes to shapes REDRAWS, and those redraws issue
 * batches carrying `onSlide` readings exactly like a fresh draw. Round 228 left
 * six of them unattributed: `explode a degraded picture` and `edit the chart the
 * user selected` both reach this path without naming a chart, so their slide
 * readings could not be joined to anything.
 *
 * Here rather than in `updateChartsInSlides`, which shares one set of syncs
 * across every chart in its batch and has no per-item seam to wrap without
 * restructuring the batching. Every scenario reaches the update path through
 * THIS wrapper — the multi-chart form has no caller outside the file — so a
 * label here covers what the rounds actually exercise. The rescale's own
 * `traceAbout({ chart: "i/n" })` still wins, because `drawKey` only mints when
 * nothing has been named.
 */
async function updateChartInSlideInner(
  scene: Scene,
  target: EditTarget,
  opts: InsertOptions = {},
  answer?: UpdateAnswer,
): Promise<EditTarget | null> {
  const updated = await updateChartsInSlides([{ scene, target, opts }]);
  const [next] = updated;
  if (answer && updated.unconfirmed.length) answer.unconfirmed = true;
  if (answer && updated.settingsGone.length) answer.settingsGone = true;
  // SAY SO WHEN NOTHING COMES BACK. `explode a degraded picture` fails by
  // reaching exactly this null — and until 2026-08-16 the round said nothing at
  // all between the deck scan and the verdict, so five failures across eight
  // rounds produced no evidence about which of them was which.
  //
  // The scenario's own note can only report what it OBSERVED: the chart is
  // still on the slide, and the update would not work. Whether the batch
  // resolved the shape, whether the picture fill was the step that failed, and
  // whether an id was refused on the way are all invisible from there.
  //
  // Upstream has no matching report. office-js#3698 is the nearest — image
  // insertion refused while another shape is selected, still in backlog — but
  // that is `setSelectedDataAsync`, not `ShapeFill.setImage`, and nothing here
  // shows a selection. #225 (large base64 fails mid-insert) and #5022 (sync
  // hangs after an image) are adjacent and neither matches either. So this is
  // ours to characterise, and it cannot be characterised without a line.
  if (!next)
    trace("update", "the update produced no target for this chart", {
      slideId: target.slideId,
      shapeId: target.shapeId,
      // The picture path is the one that fails intermittently, so whether this
      // update was carrying one is the first thing a reader needs.
      asPicture: !!opts.pictureBase64,
      parts: target.partIds?.length ?? 0,
      // Refusals are cumulative for the session; a reader differences them
      // against the scenario's own start, exactly as `updateLossNote` does.
      idRefusals: hostFrictionCounts().idRefusals,
    });
  return next ?? null;
}

/**
 * DOES AN UPDATE LEAVE THE REST OF AN UNGROUPED CHART BEHIND?
 *
 * The open question this exists to settle. PowerPoint on the web ungroups every
 * chart it cannot group, so an ungrouped chart's identity is its
 * CHART_PARTS_TAG — the list naming its other shapes. That list is built by
 * `reading back an ungrouped chart's shape ids`, which is the ONE `GetItem(id)`
 * refusal site still firing: 56 of 57 archived rounds carry it, round 081
 * included.
 *
 * THE EXPOSURE IS NARROWER THAN THE HEADLINE SUGGESTS, and this comment said
 * otherwise for a day. Every round reports 9 to 12 charts with "no parts list",
 * which reads like 9 to 12 charts that lost one — but the tag is only ever
 * written for UNGROUPED charts, because a grouped chart's shapes live inside the
 * group and are deleted with it. Most of that count is grouped charts correctly
 * having nothing to list. The rounds agree: `not grouping` runs 0 to 4 per round
 * while "no parts list" sits at 9 to 12, moving independently of it.
 *
 * So the population at risk is the UNGROUPED charts whose id read-back was
 * refused, which some rounds do not contain at all — round 082 grouped 20 of 20
 * and could not have answered this question either way.
 *
 * The consequence is written down beside that read — "the chart grows by a
 * whole chart on every edit", because the update deletes the one shape it can
 * name and redraws all of them. NOBODY HAS EVER SEEN IT HAPPEN. The scenario
 * that would notice passes 57 of 57, and no round records whether one of those
 * 9-to-12 charts was ever the one an update touched.
 *
 * ONE READING, AND IT IS `growth`. The slide's own top-level shape count before
 * the update against the same count after it, both taken from the host in their
 * own contexts. If an update strands the rest of a chart, the slide ends with
 * more shapes on it than it started with. If it does not, the count comes back.
 *
 * THE SECOND DRAFT REPORTED `drew - removed` AND CALLED IT THE STRANDING, and
 * round 082 refuted it in its own first line: every entry read `before: 3,
 * after: 3` — nothing left behind at all — beside a `shortfall` of 23. Three
 * different units were being subtracted from each other. `drew` counts the
 * shapes INSIDE a chart, `removed` counts delete CALLS, and `before`/`after`
 * count TOP-LEVEL shapes on the slide. A grouped chart is one top-level shape
 * however many it contains, so deleting it is one call and redrawing it is one
 * shape — and 24 minus 1 is 23 of nothing.
 *
 * The tell was there without the host: `shortfall` and `unexplained` summed to
 * zero on every line, so the pair carried one bit between them. That is the same
 * flaw as the FIRST draft, which reported an identity and read zero on the sick
 * case and the healthy one alike. Two drafts, two arrangements of numbers that
 * could only come out one way.
 *
 * `removed` and `drew` are still recorded, as context and in their own names,
 * because knowing an update deleted one thing and drew twenty-four is worth
 * having when reading a growth of zero. They are not subtracted from anything.
 *
 * `withParts` stays beside it: growth on a chart that HAD its parts list is an
 * ordinary change of size, and growth on one that did not is the stranding this
 * exists to catch.
 */
function reportOrphanedShapes(
  before: Map<string, number>,
  after: Map<string, number>,
  churn: Map<string, { removed: number; drew: number; charts: number; withParts: number; atRisk: number }>,
  /** Slides whose two reads disagreed — kept, but not to be weighed as settled. */
  unsettled: Set<string> = new Set(),
): void {
  for (const [slideId, c] of churn) {
    const b = before.get(slideId);
    const a = after.get(slideId);
    // Both ends or no reading. A missing count is not a zero, and treating it as
    // one would invent orphans on a slide nobody could count.
    if (typeof b !== "number" || typeof a !== "number") continue;
    trace("update", "shapes left on the slide after an in-place update", {
      slideId,
      before: b,
      after: a,
      // THE READING. Top-level shapes the slide gained across the update, host-
      // measured at both ends. Zero means the update replaced what it removed.
      growth: a - b,
      // THE MARK OF A READING TWO HOST READS AGREED ON. Round 084 produced
      // growth lines from a single read and every non-zero one was a phantom —
      // the host lagging an addGroup it had already committed. Entries without
      // this field come from that build and cannot be told apart from real
      // growth by their values alone, so the pool quarantines them.
      //
      // A MEASUREMENT, NOT A LITERAL. This was hardcoded `true`, which was
      // tautologically correct only because a disagreeing slide never reached
      // here — it was dropped upstream. Now that the second read is kept, the
      // flag has to say which it is, or it would assert agreement about the one
      // fifth of readings that had none. Third time this session a field turned
      // out to be stating a conclusion rather than reporting one.
      settled: !unsettled.has(slideId),
      charts: c.charts,
      // The discriminator. Growth on charts that HAD a parts list is an ordinary
      // change of size; growth on charts without one is the stranding.
      withParts: c.withParts,
      // UNGROUPED AND UNLISTED — the only charts that can strand anything. A
      // reading of zero growth over zero at-risk charts is not an all-clear.
      atRisk: c.atRisk,
      // CONTEXT, IN THEIR OWN UNITS, and never subtracted from anything above.
      // `removed` counts delete CALLS — one for a group however many shapes it
      // holds — and `drew` counts the shapes a chart contains. Neither is
      // comparable with a top-level slide count, and treating them as though
      // they were is what the second draft of this got wrong.
      removedCalls: c.removed,
      drewInner: c.drew,
    });
  }
}

/**
 * Second chance for the shapes a by-id lookup would not resolve.
 *
 * PowerPoint on the web refuses `shapes.getItem(id)` for shapes a run has
 * recently created, and answers a collection read of the same slide perfectly
 * well. Every other user of that asymmetry in this file recovered a TAG with it;
 * this recovers the update itself, which is the one place the refusal was still
 * being read as "the user deleted this chart".
 *
 * Returns the shapes it could re-acquire, keyed by the ENTRY that asked — never
 * by shape id. PowerPoint numbers shapes per slide, so two charts on different
 * slides routinely share an id (423 of the 469 archived decks that carry an
 * inventory hold two `PowerChart` groups under one id), and a map keyed on the
 * id let the later slide's shape overwrite the earlier one's: both charts then
 * held the SAME proxy, one redraw deleted the other chart's group and left its
 * own old one under the new, and drew at the other slide's position. A shape
 * genuinely absent from its slide is absent from the collection too, so it is
 * simply not in the map, and the caller drops it exactly as before.
 *
 * An ungrouped chart's PARTS come back with it. The collection that confirms
 * the tagged shape lists every part of the chart too, and the by-id lookups
 * that would have confirmed them died in the same refused sync — so without
 * this the delete took the anchor alone and the rest of the chart stayed under
 * every redraw, untracked, because the new parts tag names only the new shapes.
 *
 * ONE EXTRA SYNC, and only when something went unanswered. Slides are read
 * once each however many charts on them were refused, because the refusals
 * arrive in batches — a whole update against a freshly added slide is the
 * shape of it — and a read per chart would turn one bad slide into a dozen
 * round trips.
 *
 * Best-effort throughout. A re-read that fails leaves the map empty and the
 * caller behaving precisely as it did before this existed, which is the only
 * safe way to add a step to a path whose other outcome is deleting someone's
 * chart.
 */
async function reReadRefusedShapes<E extends { it: { target: EditTarget }; old: PowerPoint.Shape }>(
  context: PowerPoint.RequestContext,
  entries: E[],
  wholeResolveRefused = false,
): Promise<Map<E, { shape: PowerPoint.Shape; parts: (PowerPoint.Shape | undefined)[] }>> {
  const out = new Map<E, { shape: PowerPoint.Shape; parts: (PowerPoint.Shape | undefined)[] }>();
  // A refused sync resolved NOTHING, so every chart in the batch is a candidate
  // — there is no way to tell from out here which lookup poisoned it, and the
  // others' proxies are just as unloaded.
  const refused = entries.filter((e) => (wholeResolveRefused || !hostAnswered(e.old)) && e.it.target.shapeId);
  if (!refused.length) return out;
  const bySlide = new Map<string, E[]>();
  for (const e of refused) {
    const asked = bySlide.get(e.it.target.slideId) ?? [];
    asked.push(e);
    bySlide.set(e.it.target.slideId, asked);
  }
  trace("update", "a by-id lookup went unanswered — re-reading the slide instead", {
    charts: refused.length,
    slides: bySlide.size,
  });
  try {
    const reads = [...bySlide.keys()].map((slideId) => {
      const shapes = context.presentation.slides.getItemOrNullObject(slideId).shapes;
      // `left,top` alongside the id, because the caller reads the live position
      // off whatever proxy it ends up with — and a recovered shape that cannot
      // say where it is costs that chart its drag delta for no reason.
      shapes.load("items/id,items/type,items/name,items/left,items/top");
      return { slideId, shapes };
    });
    await boundedSync(context, "re-reading a slide whose shape ids were refused");
    for (const { slideId, shapes } of reads) {
      const items = loadedValue(() => shapes.items);
      if (!items?.length) continue;
      // Matched within THIS slide's own collection: an id means something only
      // beside the slide it was read from.
      const byId = new Map<string, PowerPoint.Shape>();
      for (const sh of items) {
        const shId = loadedValue(() => sh.id);
        if (typeof shId === "string" && !byId.has(shId)) byId.set(shId, sh);
      }
      const listed = (id: string) => byId.get(id);
      for (const e of bySlide.get(slideId) ?? []) {
        const shape = listed(e.it.target.shapeId);
        if (shape) out.set(e, { shape, parts: (e.it.target.partIds ?? []).map((id) => listed(id)) });
      }
    }
  } catch (err) {
    trace("update", "the re-read of a refused slide would not answer either", { error: errorText(err) });
    return out;
  }
  await loadRecoveredFills(
    context,
    [...out.values()].map((r) => r.shape),
  );
  trace("update", "re-read recovered shapes a by-id lookup had refused", {
    asked: refused.length,
    recovered: out.size,
    // The parts of ungrouped charts the same read listed, against the parts the
    // chart claims. A short answer here is the host re-keying shapes it listed
    // under other ids (see `deleteShapesById`) and leaves those parts behind.
    partsAsked: refused.reduce((n, e) => n + (e.it.target.partIds?.length ?? 0), 0),
    partsListed: [...out.values()].reduce((n, r) => n + r.parts.filter(Boolean).length, 0),
  });
  return out;
}

/**
 * The fill type of the anchors a re-read recovered, in a sync of its own. A recovered anchor's fill was never read, and "the
 * old chart's other shapes could not be counted" was said over a picture, which has none (the stored `render` flag cannot
 * say it: see `unlistedOldShapes`). Apart from the re-read so that a host that refuses a fill read costs this answer only,
 * never the recovery itself; a refusal leaves the fill unread, which is what it was.
 */
async function loadRecoveredFills(context: PowerPoint.RequestContext, shapes: PowerPoint.Shape[]): Promise<void> {
  if (!shapes.length) return;
  try {
    for (const sh of shapes) sh.fill.load("type");
    await boundedSync(context, "reading the fill of recovered anchors");
  } catch (err) {
    trace("update", "the recovered anchors' fill would not answer", { error: errorText(err) });
  }
}

/**
 * The parts of an ungrouped chart that are there to be deleted with it.
 *
 * A part the by-id lookup confirmed (`isLive`), else the one the slide's own
 * collection listed under that id when the lookup was refused — appearing in the
 * slide's collection is positive proof the shape exists, the same proof that
 * re-acquires the tagged shape. A part neither source confirms is left alone:
 * deleting a shape we cannot see risks taking something that is not ours, while
 * a stray under the redraw is a visible, fixable outcome and a wrong delete is
 * neither.
 *
 * `listed` is aligned with `parts` (both follow the chart's `partIds`), which is
 * what keeps one part from being deleted twice through two proxies.
 */
function confirmedParts(parts: PowerPoint.Shape[], listed: (PowerPoint.Shape | undefined)[]): PowerPoint.Shape[] {
  const there: PowerPoint.Shape[] = [];
  parts.forEach((p, k) => {
    const shape = isLive(p) ? p : listed[k];
    if (shape) there.push(shape);
  });
  return there;
}

/** The positions in `parts` the host confirmed (what `confirmedParts` deletes), so a caller can name them by id. */
function confirmedAt(parts: PowerPoint.Shape[], listed: (PowerPoint.Shape | undefined)[]): number[] {
  const at: number[] = [];
  parts.forEach((p, k) => {
    if (isLive(p) || listed[k]) at.push(k);
  });
  return at;
}

/**
 * The chart's listed parts with every one that is readable and NOT demonstrably
 * the chart's own taken out, `parts` and `listed` kept aligned. A part the host
 * has not answered for (null, or not in the re-read) is passed through: it is
 * never deleted or written either (`confirmedParts`, `isLive`), and dropping it
 * would only change the one-for-one count the in-place path checks.
 *
 * `leave` is what `partsNamedByAnotherChart` ruled out (another chart's anchor,
 * a part someone else drew, a part nobody can vouch for). `owned` is what it ruled
 * IN: the part's own tag names this chart, which needs no name test. Every other
 * part has no owner tag and is kept only if it carries an engine-style name.
 */
function ownParts(
  parts: PowerPoint.Shape[],
  listed: (PowerPoint.Shape | undefined)[],
  ids: string[],
  verdict: { leave?: Set<string>; owned?: Set<string> },
): { parts: PowerPoint.Shape[]; listed: (PowerPoint.Shape | undefined)[]; ids: string[] } {
  const keep = parts.map((p, k) => {
    if (verdict.leave?.has(ids[k])) return false;
    const shape = isLive(p) ? p : listed[k];
    if (!shape) return true;
    if (verdict.owned?.has(ids[k])) return true;
    const ok = drawnByEngine(shape);
    if (!ok) trace("update", "a listed part does not carry an engine-style name — leaving it alone", { index: k });
    return ok;
  });
  return {
    parts: parts.filter((_, k) => keep[k]),
    listed: listed.length ? listed.filter((_, k) => keep[k]) : listed,
    ids: ids.filter((_, k) => keep[k]),
  };
}

/**
 * What an update hands back for a chart whose group-and-tag step produced no
 * target at all — three different situations that look identical from here.
 *
 * Extracted because getting one of the three wrong is invisible in a green
 * suite and expensive on a real host, and because the state that produces it
 * needs four simultaneous host failures to reproduce end-to-end. The rule is
 * pure; it should be checkable without a PowerPoint.
 *
 * - **Drew, then lost its identity.** `groupAndTagAll` could not group it,
 *   could not tag it, and could not even read an id back — a real PowerPoint
 *   did all three in one scenario on 2026-08-06, ending `reading back where the
 *   charts landed | InvalidParam passed to GetItem(id)`. The chart is on the
 *   slide and carries no config, so it is `no-config`: THERE, but not
 *   re-openable. This case used to return the target bare, and that hole is why
 *   the settle pass never ran on that host — `lost` stayed undefined, the
 *   `no-config` filter matched nothing, and `settleUntaggedCharts` returned
 *   before it could even trace. Five "tagging failed" events in one run and not
 *   one settle attempt, which from outside looked exactly like a settle that
 *   had tried and failed. Two entirely different bugs; only one was real.
 * - **Wrecked before it drew.** A stop broke in after the delete committed, so
 *   the shapes are gone and the old `shapeId` names something deleted:
 *   `unknown-shape`. Returning it bare was the original trap — the pane kept it
 *   as the live edit target, printed "Done." in green, and the next push
 *   resolved a dead id and told the user their chart was gone.
 * - **Neither.** A stop broke in BEFORE the delete committed. The chart still
 *   has its shapes and its old target is still true, so it comes back untouched.
 */
export function targetWithNoTagResult(old: EditTarget, o: { drew: boolean; wrecked: boolean }): EditTarget {
  if (o.wrecked && !o.drew) return { ...old, lost: "unknown-shape" };
  if (o.drew) return { ...old, lost: "no-config" };
  return old;
}

/** Whether a target still carries an answer a previous call left on it, which is never a question. */
const hasAnAnswer = (t: EditTarget): boolean => !!t.size || hasUpdateAnswer(t);

/** The target without the answer a previous update left on it. See `updateChartsInSlides`. */
function withoutSize(target: EditTarget): EditTarget {
  const { size: _size, ...rest } = withoutUpdateAnswer(target);
  return rest;
}

/**
 * `targets` with the per-chart answer attached — see `UpdatedTargets`.
 *
 * `touchedAs` maps an index in `targets` to the index of the chart asked about
 * that it answers for, and holds ONLY the charts this call touched: the rest stay
 * `null`. Built from the call's own bookkeeping rather than read back off the
 * targets, because a target cannot say it: the one a Stop left alone and the one
 * an in-place edit returned are the same object.
 */
function withPerItemAnswer(
  targets: EditTarget[],
  touchedAs: Map<number, number>,
  asked: number,
  unproven: ReadonlySet<number> = new Set(),
  noConfig: ReadonlySet<number> = new Set(),
): UpdatedTargets {
  const perItem = Array.from({ length: asked }, (): EditTarget | null => null);
  for (const [i, k] of touchedAs) perItem[k] = targets[i] ?? null;
  Object.defineProperty(targets, "unconfirmed", { value: [...unproven].sort((a, b) => a - b) });
  Object.defineProperty(targets, "settingsGone", { value: [...noConfig].sort((a, b) => a - b) });
  return Object.defineProperty(targets, "perItem", { value: perItem }) as UpdatedTargets;
}

/**
 * The charts an update drew whose config tag did not land, as the settle pass
 * wants them — keyed by their index in `updated`.
 *
 * Same contract as the insert path: charts whose config tag the drawing context
 * could not write, settled and tagged from a fresh one afterwards. This is the
 * path `same scale across the deck` drives, and the one that reported "3 of 8
 * charts carry the shared scale" on a real host.
 */
function chartsToSettle(
  updated: EditTarget[],
  planned: (string | undefined)[],
  untargeted: Set<number>,
  drawn: Map<number, ChartBox>,
): {
  key: string;
  slideId: string;
  tagData: string;
  shapeId?: string;
  box?: ChartBox;
}[] {
  return (
    updated
      // `planned`, not `items` — the two are different index spaces the moment a
      // single item is filtered out, and mixing them tagged the wrong chart.
      .map((t, i) => ({ t, i, tagData: planned[i] }))
      .filter(({ t, tagData }) => t.lost === "no-config" && tagData)
      .map(({ t, i, tagData }) => ({
        key: String(i),
        slideId: t.slideId,
        tagData: tagData!,
        // Omitted for a chart whose new shapes were never read back: its
        // `shapeId` names the shape THIS call deleted. Handing that to the settle
        // buys a guaranteed failure on a dead id in place of the collection
        // search that is the only thing left with a chance.
        shapeId: untargeted.has(i) ? undefined : t.shapeId,
        // With no id the name search has only where the chart was drawn to tell it from a table beside it.
        box: untargeted.has(i) ? drawn.get(i) : undefined,
      }))
  );
}

/**
 * Delete named shapes from one slide, in a context of its own.
 *
 * A fresh context on purpose: this runs after a redraw that stalled, and the
 * context it stalled in is exactly the one that cannot be trusted to carry a
 * repair. Best-effort — a stray that will not go is worth less than the
 * recovery that follows it. The count it answers is what the slide still lists after the delete, not the deletes queued: a
 * host that ignores `delete()` throws nothing.
 */
export function deleteShapesById(
  slideId: string,
  ids: string[],
  /**
   * Filled with how many of the shapes the delete is NOT confirmed for: the listing behind it never answered or could not be
   * trusted, so "gone" is not what it says and the number returned does not count them. Distinct from a shape the host kept
   * (that one is proven, and is simply not in the number returned). A caller that says what stays says these "may" stay.
   */
  report?: { unconfirmed: number },
): Promise<number> {
  // A sweep of wreckage: after a Stop it waits out the view settle and is then sent (`unwinding`), not abandoned.
  return unwinding(() => sweepShapesById(slideId, ids, report));
}

async function sweepShapesById(slideId: string, ids: string[], report?: { unconfirmed: number }): Promise<number> {
  const first: SweepOnce = { unconfirmed: 0, stayed: 0, asked: [] };
  const gone = await sweepOnce(slideId, ids, first);
  if (report) report.unconfirmed += first.unconfirmed;
  if (!first.stayed) return gone;
  // ONE EARLY READ SAID "STAYED", AND THE HOST LISTS A DELETE LATE (trace h2): read again, patiently, before the note says so.
  const again = await readUntilGone(slideId, first.asked, async (left) => {
    const second: SweepOnce = { unconfirmed: 0, stayed: 0, asked: [] };
    await sweepOnce(slideId, left, second);
  });
  const stillThere = again.stopped ? 0 : (again.left?.length ?? 0);
  // A Stop, a host that answered no listing, or a listing that is not the whole slide (a short one names none of them too): what it
  // does not name is not KNOWN to be gone, so "may remain", never "could not be removed" and never counted gone.
  const proven = !again.stopped && !!again.left && !!again.facts?.whole;
  const recovered = proven ? Math.max(0, first.stayed - stillThere) : 0;
  const unknown = proven ? 0 : first.stayed - stillThere;
  if (report) report.unconfirmed += unknown;
  trace(
    "insert",
    stillThere && !again.stopped
      ? "the host ignored the delete of wreckage"
      : "the delete of wreckage showed up late or not at all",
    { slideId, asked: first.asked.length, stayed: stillThere, recovered, reads: again.reads, stopped: again.stopped },
  );
  if (recovered) forgetShapesDrawnOn(slideId, recovered);
  return gone + recovered;
}

/** What one pass of the sweep found: the ids it asked to delete, how many a listing still named after it, and how many nobody vouches for. */
interface SweepOnce {
  unconfirmed: number;
  stayed: number;
  asked: string[];
}

async function sweepOnce(slideId: string, ids: string[], report: SweepOnce): Promise<number> {
  if (!ids.length) return 0;
  // BEFORE the attempt, not after it. These ids are wreckage from a redraw that
  // stalled, so they are no longer ids this host will vouch for whether or not
  // the sweep manages to take them. The asymmetry decides it: forgetting a shape
  // that turns out to survive costs the probe one deferral, which is honest,
  // while keeping one that is gone produces a confident `unreadable` that reads
  // as office-js #2903. Rounds 242 and 243 are what that looks like.
  forgetNamedShape(ids);
  try {
    return await ppRun(async (context) => {
      const slide = context.presentation.slides.getItemOrNullObject(slideId);
      queueNullCheck(slide);
      await context.sync();
      if (!isLive(slide)) {
        trace("insert", "wreckage sweep could not resolve the slide", { slideId, strays: ids.length });
        return 0;
      }
      const shapes = ids.map((id) => slide.shapes.getItemOrNullObject(id));
      for (const s of shapes) queueNullCheck(s);
      // How many shapes the slide holds before any delete, in the sync that resolves them: see `idsStillOnSlide`.
      const countBefore = queueSlideShapeCount(() => slide);
      const listingBefore = queueSlideShapeIds(() => slide);
      await context.sync();
      const idsBefore = readSlideShapeIds(listingBefore);
      let gone = 0;
      let unresolved = 0;
      const queuedIds: string[] = [];
      for (const [k, s] of shapes.entries()) {
        // Through `isLive`, not a raw `s.isNullObject`. Every id here names a
        // shape that COMMITTED, so it is on the slide by construction — a host
        // that will not resolve it has not told us the stray is gone. The raw
        // read was worse than wrong: on an unanswered proxy it throws
        // `PropertyNotLoaded`, which took the whole sweep down and left the
        // catch below reporting 0 for the addressable strays too.
        if (!isLive(s)) {
          unresolved++;
          continue;
        }
        s.delete();
        queuedIds.push(ids[k]);
        gone++;
      }
      // The slide's own listing and shape count, queued behind the deletes so the same sync answers them: `delete()`
      // on a host that ignores it does not throw, and a count taken at the call said "gone" over shapes still on the
      // slide (the caller then said nothing). A listing that answers is not a listing that is true (short, empty, hollow
      // or under ids we hold nothing for), so it is checked against the counts: see `idsStillOnSlide`.
      const after = queueSlideShapeIds(() => slide);
      const countAfter = queueSlideShapeCount(() => slide);
      await context.sync();
      const { stayed, unproven } = idsStillOnSlide(
        after,
        queuedIds,
        { before: shapeCountOf(countBefore), after: shapeCountOf(countAfter) },
        idsBefore,
      );
      report.stayed = stayed;
      report.asked = queuedIds;
      // Of the rest, nothing is known when no listing proven whole (or count) answered: not counted gone, and said as unconfirmed.
      const unknown = unproven ? queuedIds.length - stayed : 0;
      if (unknown) {
        trace("insert", "nothing the host answered says the wreckage is gone", {
          slideId,
          asked: queuedIds.length,
          stayed,
        });
        report.unconfirmed += unknown;
      }
      // An id the host would not resolve was neither seen on the slide nor deleted: the note says "may remain", never "could not be
      // removed" (a delete nobody answered, then a rollback, left the slide empty under that sentence on 2026-12-23).
      if (unresolved) report.unconfirmed += unresolved;
      gone -= stayed + unknown;
      /**
       * A COLLECTION-READ FALLBACK WAS BUILT HERE AND REMOVED. Do not add it
       * back without reading this and `docs/BACKLOG.md`'s "THE RE-READ NEVER
       * MATCHES OUR IDS".
       *
       * The reasoning that gets you here is sound and I followed it: a by-id
       * lookup through a slide handle a sync old is the one thing this host
       * reliably refuses, a collection read is the one thing it honours, and
       * `reReadRefusedShapes` uses exactly that asymmetry on the update path
       * every round. When the sweep is refused it leaves everything — 239
       * refused sweeps across the archive left 248 shapes and never took a
       * partial bite — and `what a chart kind costs` walked its slide from 0 to
       * 61 shapes that way before the tab died on 2026-09-07.
       *
       * ROUND 431 MEASURED IT AND IT REPAIRS NOTHING. The fallback fired seven
       * times, threw never, and recovered zero every time while the collection
       * happily listed shapes:
       *
       *     asked  1  listed  8   recovered 0
       *     asked  1  listed 12   recovered 0
       *     asked 10  listed 14   recovered 0
       *     asked  1  listed 31   recovered 0
       *
       * The shapes ARE there and the host DOES list them. It lists them under
       * ids that are not the ones it returned at creation, so nothing we hold
       * matches. That is the defect rounds 068/069 named, `matched 0` against
       * `listed 9, 10, 16, 17`, and its own entry records that a 1.5-second
       * settle does not change it. `reReadRefusedShapes` succeeds because the
       * charts it re-reads were drawn in an EARLIER round and have settled; a
       * shape drawn seconds ago is a different population and I generalised
       * across it.
       *
       * So the fallback cost one extra sync per refused sweep — eight a round
       * here, on a host where office-js#6329 says every sync forces a document
       * save — and repaired nothing. Matching by anything other than id (name,
       * or "the last N on the slide") is how the grouping fallback works and is
       * not legal for a DELETE: it would take shapes the caller never named.
       *
       * The route this leaves is the one the backlog already parks:
       * `bindings.add` takes the live Shape proxy inside the batch that created
       * it, with no id round trip and no collection read — the two things that
       * fail above.
       */
      // The strays were drawn by this run by construction, so the slide's count
      // owes back every one the sweep committed — and this is the sweep that
      // runs before `slideHoldsOnlyChart`, which now reads that count.
      forgetShapesDrawnOn(slideId, gone);
      // Say what was left. Both callers use this sweep as the precondition for
      // what they do next — the picture fallback draws over whatever is still
      // there, `slideHoldsOnlyChart` gates the slide swap on the slide being
      // clean, and Stop's promise that nothing is left behind rests on it —
      // and all three used to be handed a bare number that could not say
      // whether it meant "nothing to do" or "could not touch any of it".
      // THE POSITIVE, not just the failure. This loop is the only place left in
      // production that resolves a shape by id through a slide handle resolved
      // a SYNC AGO, and `shape-resolve-held-slide-proxy` — the probe that asks
      // whether this host permits that — has answered `no-scratch-shape` in all
      // 133 archived rounds and will keep doing so: it needs an id for a fresh
      // shape, which this host refuses to give.
      //
      // So this sweep is the only witness, and until now it testified only
      // against: a line when the host would not resolve, nothing at all when it
      // did. An absent failure line is not an answer — a healthy round sweeps no
      // wreckage and produces the same silence.
      if (gone)
        trace("insert", "resolved a shape by id through a slide handle a sync old", { slideId, resolved: gone });
      if (unresolved) trace("insert", "wreckage the host would not resolve", { slideId, unresolved, swept: gone });
      return gone;
    });
  } catch {
    // The sweep itself threw (a refused or a timed-out sync): a delete it queued may have landed, so none is confirmed either way.
    report.unconfirmed += ids.length;
    return 0;
  }
}

/** One chart to update, as the caller asked for it. */
interface UpdateItem {
  scene: Scene;
  target: EditTarget;
  opts?: InsertOptions;
}

/** A chart whose old shape the host confirmed, with everything read about it in the same syncs. */
interface ResolvedChart {
  it: UpdateItem;
  /** The chart's place in what was asked. See `withPerItemAnswer`. */
  k: number;
  old: PowerPoint.Shape;
  parts: PowerPoint.Shape[];
  /** A grouped chart's members, read in the resolve sync. See `queueGroupMembers`. */
  groupMembers: PowerPoint.ShapeScopedCollection | undefined;
  /** The config and scene-fingerprint tags, read in the same sync. */
  wasConfig: PowerPoint.Tag | undefined;
  /** The anchor's draw nonce tag, read in the same sync: see `ownAnchors`. */
  wasDraw: PowerPoint.Tag | undefined;
  wasScene: PowerPoint.Tag | undefined;
  /** The shape came back from a collection read, which is positive proof it exists. */
  reacquired: boolean;
  /** The parts the slide's own collection listed, when the by-id lookups were refused. */
  listedParts: (PowerPoint.Shape | undefined)[];
  /** The slide ids of `parts`, one each and in the same order: what a delete of them is named by. */
  partIds: string[];
  /**
   * Every id the chart's parts list named when it was asked about, whatever any read of the slide said of it. A short
   * listing drops ids from `partIds` (they read as not on the slide), so what an update kept is judged against these.
   */
  listedIds: string[];
  /** The listed ids that provably belong to ANOTHER chart: never this chart's to delete, and never counted as left behind. */
  another: Set<string>;
  /**
   * The anchor was dragged away from its parts and its own binding says it is the original (`judgeList`): its parts are not where an
   * in-place write would put them, so the chart is redrawn, never written in place.
   */
  partsApart?: true;
  /** Where the chart sits on the slide now. */
  at: { left: number; top: number };
}

/** The ids each of these slides lists, in one sync; a slide the host would not list has no entry. */
async function idsOnSlides(
  context: PowerPoint.RequestContext,
  slides: string[],
  why: string,
): Promise<Map<string, Set<string>>> {
  const present = new Map<string, Set<string>>();
  try {
    const reads = slides.map((slideId) => {
      const shapes = context.presentation.slides.getItemOrNullObject(slideId).shapes;
      shapes.load("items/id");
      return { slideId, shapes };
    });
    await boundedSync(context, why);
    for (const { slideId, shapes } of reads) {
      const items = loadedValue(() => shapes.items);
      if (!items) continue;
      const ids = new Set<string>();
      for (const sh of items) {
        const id = loadedValue(() => sh.id);
        if (typeof id === "string") ids.add(id);
      }
      present.set(slideId, ids);
    }
  } catch (err) {
    trace("update", "could not list a slide to check a parts list against", { error: errorText(err) });
  }
  return present;
}

/**
 * Each chart's parts list cut down to the ids that are on its slide.
 *
 * The list is read out of a deck we may not have written, and every id in it
 * used to cost the host a by-id lookup (200,000 ids, 200,000 lookups) and every
 * neighbour a comparison. A shape that is not on the slide cannot be deleted or
 * written to, so it is dropped here, once, before anything is queued for it, and
 * the cost of an update is bounded by what the slide holds, not by what a tag
 * says. A slide the host will not list gets no parts list at all: the chart is
 * then redrawn alone and its parts are left where they are, which is a visible,
 * fixable stray and never a wrong delete.
 */
async function withListsOnTheSlide<T extends { it: UpdateItem }>(
  context: PowerPoint.RequestContext,
  charts: T[],
): Promise<T[]> {
  const slides = [...new Set(charts.filter((c) => c.it.target.partIds?.length).map((c) => c.it.target.slideId))];
  if (!slides.length) return charts;
  const present = await idsOnSlides(context, slides, "listing the shapes a parts list may name");
  // A LISTING THAT LACKS A LISTED ID MAY BE SHORT, and a short one cuts a part out of the list: it reads as not on the
  // slide, so it is neither deleted nor said to be left (a host that answers a collection read short, once). Asked once
  // more, only for the slides where an id is missing, so a slide whose parts are all there costs nothing; an id the
  // user deleted by hand is still missing the second time and is dropped as before.
  const short = slides.filter((slideId) => {
    const there = present.get(slideId);
    return charts.some(
      (c) => c.it.target.slideId === slideId && there && c.it.target.partIds?.some((id) => !there.has(id)),
    );
  });
  if (short.length) {
    const again = await idsOnSlides(context, short, "listing the shapes a parts list names once more");
    for (const [slideId, ids] of again) present.set(slideId, ids);
  }
  // The lists of one slide's charts are about its shapes, each named once: the
  // sum cannot honestly pass what the slide holds, and twice that has room for
  // every Ctrl+D copy. A list past it is a tag naming shapes it has no right to,
  // so that chart is redrawn alone and its parts left where they are.
  const spent = new Map<string, number>();
  return charts.map((c) => {
    const listed = c.it.target.partIds;
    if (!listed?.length) return c;
    const there = present.get(c.it.target.slideId);
    let partIds = there ? listed.filter((id) => there.has(id)) : undefined;
    if (there && partIds) {
      const total = (spent.get(c.it.target.slideId) ?? 0) + partIds.length;
      spent.set(c.it.target.slideId, total);
      if (total > there.size * 2) {
        trace(
          "update",
          "the parts lists of a slide's charts name more shapes than it holds — leaving the parts alone",
          {
            slideId: c.it.target.slideId,
            shapeId: c.it.target.shapeId,
            listed: partIds.length,
            onSlide: there.size,
          },
        );
        partIds = undefined;
      }
    }
    return { ...c, it: { ...c.it, target: { ...c.it.target, partIds } } };
  });
}

/**
 * A slide the host answered null for is gone only when the deck's own slide list agrees. Listed there, or the list not read, the
 * chart is unconfirmed: "That chart is no longer on the slide" would be said of a chart the deck lists. Asked only for a null
 * answer (`slideIdsListed`), so a run in which every slide resolves adds no sync.
 */
async function keepListedSlidesUnproven(
  context: PowerPoint.RequestContext,
  found: { it: UpdateItem; slide: PowerPoint.Slide; k: number }[],
  unproven: Set<number>,
): Promise<void> {
  const nulled = found.filter(({ slide }) => loadedValue(() => slide.isNullObject) === true);
  if (!nulled.length) return;
  const listed = await slideIdsListed(
    context,
    nulled.map(({ it }) => it.target.slideId),
  );
  for (const { it, k } of nulled) if (!listed || listed.has(it.target.slideId)) unproven.add(k);
}

/**
 * What each chart's parts list comes to once the other charts and the anchor have been asked: which listed parts are its own to rewrite or
 * delete (`ownParts`), and whether its anchor alone was dragged away from them (`judgeList`).
 */
async function settleListedParts<
  E extends {
    it: UpdateItem;
    k: number;
    old: PowerPoint.Shape;
    parts: PowerPoint.Shape[];
    wasConfig: PowerPoint.Tag | undefined;
  },
>(
  withOld: E[],
  recovered: Map<E, { shape: PowerPoint.Shape; parts: (PowerPoint.Shape | undefined)[] }>,
  v: {
    foreign: Set<E>;
    leave: Map<E, Set<string>>;
    owned: Map<E, Set<string>>;
    another: Map<E, Set<string>>;
  },
  items: UpdateItem[],
) {
  const { foreign, leave, owned, another } = v;
  const settled = [];
  for (const e of withOld) {
    const again = recovered.get(e);
    const base = foreign.has(e) ? { ...e, parts: [] as PowerPoint.Shape[] } : e;
    const listedParts = again && !foreign.has(e) ? again.parts : ([] as (PowerPoint.Shape | undefined)[]);
    // The tag is read from a deck the user may not have written: keep only the
    // listed shapes that show they carry an engine-style name. See `part-evidence.ts`.
    // A legacy chart's Ctrl+D copy names the original's shapes: when the listed parts say so, the whole list is another chart's.
    const judged = await judgeList(e, base.parts, listedParts, {
      foreign: foreign.has(e),
      owned: owned.get(e),
      leave: leave.get(e),
      another: another.get(e),
    });
    const { notMine, draggedHome } = judged;
    // The anchor alone was dragged and its own binding says it is the original: only the parts the scene vouches for are its to delete.
    const apart = draggedHome ? new Set(draggedHome) : undefined;
    const notVouched = apart ? (e.it.target.partIds ?? []).filter((_, k) => !apart.has(k)) : [];
    const leaveE = notMine
      ? new Set(e.it.target.partIds)
      : apart
        ? new Set([...(leave.get(e) ?? []), ...notVouched])
        : leave.get(e);
    const own = ownParts(base.parts, listedParts, e.it.target.partIds ?? [], { leave: leaveE, owned: owned.get(e) });
    // What the ask named, before any short listing or verdict cut it: the ids an update that kept shapes is judged by.
    const asked = {
      listedIds: items[e.k].target.partIds ?? [],
      another: (notMine ? leaveE : another.get(e)) ?? new Set<string>(),
    };
    const apartFrom = apart ? { partsApart: true as const } : {};
    settled.push(
      again
        ? {
            ...base,
            ...asked,
            ...apartFrom,
            parts: own.parts,
            old: again.shape,
            reacquired: true,
            listedParts: own.listed,
            partIds: own.ids,
          }
        : {
            ...base,
            ...asked,
            ...apartFrom,
            parts: own.parts,
            reacquired: false,
            listedParts: own.listed,
            partIds: own.ids,
          },
    );
  }

  return settled;
}

/**
 * Steps 1 of an update: find each chart's slide and old shapes, and keep the
 * ones the host confirms are still there. Empty when none are.
 */
async function resolveChartsToUpdate(
  context: PowerPoint.RequestContext,
  items: UpdateItem[],
  unproven: Set<number>,
  noConfig: Set<number>,
): Promise<ResolvedChart[]> {
  // 1. Resolve every old shape — one sync for all of them.
  //
  // getItemOrNullObject, never getItem: a target names a slide that the user
  // may have deleted, undone, or closed since we read it, and getItem THROWS
  // on a stale id — "InvalidParam passed to GetItem(id)", code 5010, which is
  // a normal condition wearing a crash's clothes. A chart whose slide is gone
  // is not an error, it is nothing to do.
  // `k` is the chart's place in what was asked. The filters below drop charts,
  // and once they have nothing else says which ones — see `withPerItemAnswer`.
  const found = items.map((it, k) => {
    const slide = context.presentation.slides.getItemOrNullObject(it.target.slideId);
    queueNullCheck(slide);
    return { it, slide, k };
  });
  await boundedSync(context, "resolving the charts' slides");

  // Confirmed present, never merely "not confirmed gone". A slide the host
  // would not answer for is one we cannot safely delete a chart off.
  const present = found.filter(({ slide }) => isLive(slide));
  // A slide the host would not ANSWER for is not a slide that is gone: the chart is unconfirmed, never reported deleted.
  for (const { slide, k } of found) if (loadedValue(() => slide.isNullObject) === undefined) unproven.add(k);
  await keepListedSlidesUnproven(context, found, unproven);
  if (!present.length) return [];
  const live = await withListsOnTheSlide(context, present);
  let sceneTexts = 0;
  const withOld = live.map(({ it, k }) => {
    // A FRESH handle for the lookups, not the one the liveness check above
    // just resolved — that one is a sync old by now, and a sync-old by-id
    // handle on a slide added this session is what the web host refuses. The
    // check keeps using its own proxy, because deciding whether the slide is
    // there is exactly what it was resolved for.
    const shapes = context.presentation.slides.getItemOrNullObject(it.target.slideId).shapes;
    const old = shapes.getItemOrNullObject(it.target.shapeId);
    // The shape's LIVE position, queued in the sync this resolution already
    // costs. The caller's EditTarget is a snapshot — the task pane holds one
    // from whenever the chart was loaded — so measuring the user's drag against
    // it reports no movement for a chart that has since been dragged, and the
    // update puts it back where it was. Only the host knows where the shape is
    // now.
    // `type` rides along with the position, on a load this sync already
    // carries. It is the discriminator the orphan instrument could not
    // otherwise get: stranding is only possible for an UNGROUPED chart,
    // because a group is deleted whole — and `partIds` cannot tell the two
    // apart, since a grouped chart has none either. Without this the reading
    // says "no growth" over a population that may have contained nothing at
    // risk, which is not an all-clear and would be read as one.
    //
    // `name,width,height` ride the same load: an ungrouped chart's tagged shape
    // IS node 0, and `tryInPlaceUpdate` checks it against the scene before it
    // writes anything. See `checkShapesAgainstScene`.
    old.load("id,left,top,type,name,width,height");
    // Whether the anchor is a picture fill (one shape) or not, asked in this same sync: see `unlistedOldShapes`.
    // A host without a fill proxy does not answer, and an unanswered fill makes the count "unknown": the stored render flag
    // does not stand in (it is wrong both ways).
    try {
      old.fill.load("type");
    } catch {
      /* unanswered */
    }
    // The config this chart was drawn from, and the fingerprint of the scene
    // it produced — both read in the sync that was already resolving the
    // shape, so the fast path below costs no extra round trip when it does
    // not apply. See `tryInPlaceUpdate`.
    //
    // Wrapped, because `old` may name a shape the user has since deleted and
    // reading `.tags` off a resolved-to-nothing proxy THROWS at queue time —
    // synchronously, out of the whole PowerPoint.run. That is not a theory:
    // the same access is what produced "Cannot read properties of undefined
    // (reading 'add')" on a real host, four times in one run. The liveness
    // check that would have caught it is a sync away, and this has to be
    // queued before it. No tags read is simply no fast path.
    let wasConfig: PowerPoint.Tag | undefined;
    let wasDraw: PowerPoint.Tag | undefined;
    let wasScene: PowerPoint.Tag | undefined;
    try {
      wasConfig = old.tags.getItemOrNullObject(CHART_TAG);
      wasConfig.load("value");
      // The anchor's draw tag, for `ownAnchors`. A target that REMEMBERS a nonce has the nonce read: one value per target,
      // bounded by the target count; a shape that took its id may hold a long value, and a tag value has no length-first
      // form to ask for, so that read is accepted rather than capped. A target WITHOUT one (an older build's chart, a
      // settle that could not write one, a scan that refused an over-long value: `nonceField`) is proven by its config tag
      // alone, which a chart that took its id also carries. Every chart this build draws holds a draw tag, so the KEY is
      // asked, never the value (nothing is transferred, and a long value is not re-read on every update): a shape that
      // holds one is not an anchor the nonce-less target was read from.
      wasDraw = old.tags.getItemOrNullObject(CHART_DRAW_TAG);
      wasDraw.load(it.target.nonce ? "value" : "key");
      // The KEY only: its text is asked for later, in batches under a budget (`readSceneTags`).
      wasScene = sceneKeyOf(old, sceneTexts++ < SCENE_FIRST_BATCH);
    } catch {
      wasConfig = undefined;
      wasDraw = undefined;
      wasScene = undefined;
    }
    // An ungrouped chart is more than its tagged shape (see CHART_PARTS_TAG).
    // Resolved in this same sync, so the delete below already knows which of
    // them the user has since removed by hand.
    const parts = (it.target.partIds ?? []).map((id) => shapes.getItemOrNullObject(id));
    // Each part has to be LOADED, not merely resolved. A getItemOrNullObject
    // proxy nobody loads takes no part in the sync, so `isNullObject` is never
    // populated and reading it throws PropertyNotLoaded — which is what
    // editing any UNGROUPED chart did, and PowerPoint on the web ungroups
    // every chart it cannot group. `old` above only escaped it by accident:
    // its load("left,top") is what put it in the sync — a REAL property,
    // which is the only kind that counts. See `queueNullCheck`.
    for (const p of parts) queuePartReads(p);
    // A GROUPED CHART HAS NO PARTS TAG BY DESIGN — its shapes live inside the
    // group and are deleted with it, so `ungroupedFallback` correctly writes
    // nothing for it. The in-place update then refused every grouped chart for
    // want of a list, which on this host is nearly all of them: 18 of 21 in
    // round 142, and the feature had never once run in 117 rounds.
    //
    // The group can be read directly at PowerPointApi 1.8 — `shape.group.shapes`
    // — which this project already requires for the rasteriser. office-js#3014
    // says sub-shapes "cannot be reached", and that note is from 2022 and is
    // now out of date; the type definitions carry `ShapeGroup.shapes` as a
    // `ShapeScopedCollection`.
    //
    // Queued in the SAME sync as the part lookups above, and only when there
    // is no parts list to use.
    //
    // **"SO IT COSTS NO EXTRA ROUND TRIP" IS WHAT THIS SAID, AND THE ARCHIVE
    // REFUTES IT.** `Shape.group` on a shape that is not a group returns
    // GeneralException — Microsoft's own reference says so — and that POISONS
    // THE SYNC it was queued in. The archive carries it 76 times across 38
    // rounds, and in the last twenty rounds it is EXACTLY 2 EVERY ROUND,
    // deterministic, always `errorLocation: Shape.group`,
    // `statement: var group = itemOrNullObject1.group;`. The very next trace
    // line is `a by-id lookup refused the whole resolve — re-reading the
    // slides instead`. So it costs a whole extra resolve, twice a round.
    //
    // WHY IT FIRES ON EVERY CHART: this is guarded by `parts.length`, and in
    // practice the parts list is not there when it is checked — `withParts`
    // is 0 across 872 charts. Every chart therefore reaches `.group`, and the
    // ones that are not groups throw.
    //
    // "HAS NEVER ONCE BEEN PRODUCED ON THIS HOST" STOOD HERE AND IS NOT WHAT
    // THAT ZERO SHOWS, corrected 2026-09-07. `withParts` is counted only on
    // charts whose in-place update was refused, and 77% of those refusals
    // are refused BECAUSE there is no parts list; the production-side
    // `gotPartsList` is 35. The behaviour this comment describes is
    // unaffected — the guard does fire on every chart — but the reason is
    // "the list is absent here", not "the list is never written".
    //
    // Which means the parts-list repair may remove this by itself: a chart
    // that arrives carrying parts never queues `.group` at all. Left to a
    // round to measure rather than restructured on that theory — the batch
    // shape here has three shipped-broken fixes on record behind it.
    const groupMembers = parts.length ? undefined : queueGroupMembers(old);
    return { it, k, old, parts, groupMembers, wasConfig, wasDraw, wasScene };
  });
  // WHAT THE BATCH ARRIVED CARRYING — the measurement the comment above asks
  // for, taken before the sync that may refuse it.
  //
  // The other `withParts` counter (`churn`, in the redraw loop) cannot answer
  // this: it is incremented only for charts whose in-place update was ALREADY
  // refused, so it counts a pool that excludes its own successes. Reading its
  // 0 as "no chart ever arrives with a parts list" is the inference that was
  // corrected on 2026-09-07. This one counts every chart in the batch,
  // whatever happens to it afterwards.
  //
  // `queuedGroup` is the population that can throw — `.group` on a shape that
  // is not a group returns GeneralException and poisons this sync. It is NOT
  // `charts - withParts`: `queueGroupMembers` also returns undefined when the
  // host is below PowerPointApi 1.8 and when the refusal is already latched
  // for this batch. Those two make it a real reading rather than a restated
  // subtraction, and the number to watch is whether it ever reaches 0.
  //
  // NO EMPTINESS GUARD, deliberately, and this line is why nobody should add
  // one. `tracePartsOutcome` needs its guard because it can be reached with
  // an empty list; this cannot. `items.length` returns at the top of the
  // function and `live.length` returns twenty lines above, so `withOld` holds
  // at least one chart by the time control gets here. A guard here would be a
  // condition no input can make false — an instrument that cannot report
  // nothing, dressed as one that checks.
  trace("update", "parts lists at the update", {
    charts: withOld.length,
    withParts: withOld.filter((e) => e.parts.length > 0).length,
    queuedGroup: withOld.filter((e) => e.groupMembers !== undefined).length,
  });
  // THE REFUSAL LANDS HERE, not on the proxies. A by-id lookup that this host
  // will not honour poisons the SYNC it was queued in — `InvalidParam passed
  // to GetItem(id)`, errorLocation `ShapeCollection.getItem` — so an
  // unguarded sync took the whole update down with it, every chart in the
  // batch included, and the caller saw only a null target.
  //
  // That is the common case rather than the exotic one: 46 of the 47 recorded
  // `explode a degraded picture` failures carry `idRefusals > 0`, and the ones
  // that could report a verdict said the chart was STILL ON THE SLIDE. An
  // update that dies wholesale over a lookup is a silent no-op on a chart the
  // user is looking at.
  let refusedResolve = false;
  try {
    await boundedSync(context, "resolving the charts' shapes");
  } catch (err) {
    // Never swallowed — recorded, then recovered from. If the re-read below
    // cannot save it either, `alive` empties and the caller behaves exactly
    // as it did before this catch existed.
    refusedResolve = true;
    trace("update", "a by-id lookup refused the whole resolve — re-reading the slides instead", {
      charts: withOld.length,
      error: errorText(err),
    });
  }

  // ASK AGAIN, before deciding anything is gone. A by-id lookup is the one
  // thing PowerPoint on the web reliably refuses, and a collection read is the
  // one thing it reliably honours — the same asymmetry the settle pass is
  // built on, and the same one `faults.refuseShapeById` was written to model.
  //
  // Two ways in. The sync refused outright, in which case NOTHING in the batch
  // resolved and every chart needs asking about; or it succeeded and left a
  // proxy unanswered, which `hostAnswered` catches. Both used to end as "the
  // user must have deleted it".
  //
  // Costs nothing on a healthy host: no refusal, nothing unanswered, no read.
  const recovered = await reReadRefusedShapes(context, withOld, refusedResolve);
  // MARKED, not merely swapped. A shape that came back from a collection read
  // is not a null-object proxy at all, so `isNullObject` never populates on it
  // and `isLive` — which reads exactly that — answers false. Substituting the
  // handle without carrying this flag walks the recovered chart straight back
  // into the predicate the re-read exists to get past, and the update goes on
  // failing with the shape sitting in its hand. It did, on the first run of
  // the test below: `recovered: 1 of 1` and a null target in the same trace.
  //
  // The flag is honest rather than a workaround: appearing in its slide's own
  // shape collection is POSITIVE proof the shape exists, and a stronger one
  // than a null-object check, which only ever reports what a by-id lookup
  // thought.
  //
  // Looked up by the ENTRY, not by its shape id: ids repeat across slides, and
  // an id-keyed lookup handed a chart that was never refused — or was refused
  // on its own slide — the proxy of whichever other slide's chart shared its
  // number. See `reReadRefusedShapes`.
  // A parts list another chart on the slide names too is not this chart's to
  // write to or delete — see `partsNamedByAnotherChart`. Asked of the ENTRIES
  // before they are re-wrapped below, because the set is keyed by them.
  const { foreign, leave, owned, another } = await partsNamedByAnotherChart(context, withOld);
  const withOldSettled = await settleListedParts(withOld, recovered, { foreign, leave, owned, another }, items);

  // A GROUP REFUSED IN THIS BATCH CANNOT BE RE-ASKED IN THIS BATCH. It is
  // recovered by the NEXT one, and the reset at the top of this function is
  // what does it.
  //
  // Three rounds went into a retry here and it never once produced an in-place
  // update. Both routes into the group are closed, for different reasons, and
  // between them there is no third:
  //
  //     the recovered proxy   the `.group.shapes` property answers, and then
  //                           the SYNC throws — round 267, `viaCollection: 1`
  //                           with `got: 0`, in production
  //     a fresh by-id proxy   the LOOKUP is what poisons the sync it joins, so
  //                           asking this way spends the same exception that
  //                           sent us here. The refusal above was a by-id
  //                           refusal; `faults.refuseShapeById` models exactly
  //                           this and the retry read `got: 0` under it too
  //
  // So the archive's sequence stands, and the fourth line is CORRECT rather
  // than wasteful:
  //
  //     resolving the charts' shapes            GeneralException
  //     a by-id lookup refused the whole resolve — re-reading the slides
  //     re-read recovered shapes                asked 1, recovered 1
  //     not updating in place — redrawing       "no readable group members"
  //
  // The shape really did come back; its GROUP did not, and nothing available
  // inside this context can fetch it. The redraw is the right answer.
  //
  // WHAT MADE THE RETRY LOOK ALIVE FOR THREE ROUNDS, because the mistake is
  // easier to repeat than to spot: `got` counted the queued proxies with
  // `filter(Boolean)`, and `queueGroupMembers` returns a PROXY — truthy the
  // instant it is queued, whether or not the host will honour it. The trace
  // read "got", the test asserted `got > 0` under the message "the retry asked
  // nothing", and both were satisfied by the act of asking. A count taken
  // before the sync cannot report what the sync returned.

  // A target whose SHAPE is gone gets the same treatment as one whose slide
  // is gone: nothing to do. Re-rendering it would resurrect a chart the user
  // deleted — an in-place update that inserts is not an update.
  //
  // STILL TRUE, and the re-read above does not weaken it: a shape the host
  // said was gone is still dropped here, and one it would not answer for
  // twice is dropped too. What changed is that silence alone no longer counts
  // as a deletion.
  // Read the live positions off the proxies BEFORE the delete below detaches
  // them; from here on `at` is where each chart actually sits on the slide.
  // And a shape that answers under the remembered id is not yet the chart: see `ownAnchors`.
  const toProve = withOldSettled.filter(({ old, reacquired }) => reacquired || isLive(old));
  const { mine: survivors, unconfirmed, noSettings } = await ownAnchors(context, toProve);
  // A shape the host never answered for, by id or by the slide's own listing, is not a shape that is gone either.
  for (const e of withOldSettled)
    if (!e.reacquired && loadedValue(() => e.old.isNullObject) === undefined) unproven.add(e.k);
  // Not the chart gone: the host could not be asked, so the chart is left as it is and the caller says so.
  for (const e of unconfirmed) unproven.add(e.k);
  // Not the chart gone either: the shape is there and holds no settings, so the chart is not found, and the caller says that.
  for (const e of noSettings) noConfig.add(e.k);
  await readSceneTags(survivors, () => boundedSync(context, "reading the charts' scene fingerprints"));
  const alive = survivors.map((e) => {
    // The live position, falling back to the caller's snapshot when the
    // host answered for the shape but not for where it is. The snapshot is
    // stale for a chart the user has since dragged, which costs that chart
    // its drag delta — a chart drawn back at its recorded origin, not a
    // failed update. Losing the whole redraw over an unread number is the
    // worse trade.
    const left = loadedValue(() => e.old.left) ?? e.it.target.left;
    const top = loadedValue(() => e.old.top) ?? e.it.target.top;
    // THE ONE PLACE the stored anchor is believed or mended, so every reader of
    // `it.target.origin` below (the redraw's frame, the in-place corner check,
    // the target handed back) sees the same one. See `withTrueAnchor`.
    return { ...e, it: withTrueAnchor(e.it, e.old, e.wasConfig, e.wasScene), at: { left, top } };
  });
  return alive;
}

/** What one slide's redraws replaced and drew, for the orphan instrument. See `reportOrphanedShapes`. */
type SlideChurn = { removed: number; drew: number; charts: number; withParts: number; atRisk: number };

/** Book one redraw's delete against its slide — only called while tracing. */
function noteChurn(churn: Map<string, SlideChurn>, it: UpdateItem, old: PowerPoint.Shape, removed: number): void {
  const c = churn.get(it.target.slideId) ?? { removed: 0, drew: 0, charts: 0, withParts: 0, atRisk: 0 };
  c.removed += removed;
  c.drew += estimateOfficeShapes(it.scene);
  c.charts += 1;
  if (it.target.partIds?.length) c.withParts += 1;
  // THE POPULATION THE QUESTION IS ABOUT. Ungrouped, and with no parts
  // list to delete by — so this update could name only its anchor and
  // the rest of the chart is what might be left behind. `partIds` alone
  // cannot say which is which because a grouped chart has none either.
  //
  // "A GROUP IS NOT AT RISK HOWEVER MANY SHAPES IT HOLDS" was the rest
  // of this sentence, and #586 ended it on 2026-08-19: a subset group
  // holds the majority the host would name and leaves the remainder
  // loose in the chart's own box, out of the parts tag on purpose. Such
  // a chart IS at risk and this line calls it safe.
  //
  // Deliberately not fixed here. The host says `group` for both, so
  // telling them apart costs a member-count load per chart on the update
  // path — and the round file already carries the other half from the
  // draw pass (`partial=N left=i:k`). `poolUpdateShortfalls` does that
  // join and prints the loose shapes beside this count, so the number
  // below is honest as long as it is never read alone. If the subset
  // branch ever starts firing on this host, buy the load.
  //
  // Read from the host's own `type`, defaulting to NOT-at-risk when it
  // could not be read: inventing risk from an unread property would
  // make the instrument cry wolf on a host that simply went quiet.
  // CASE-FOLDED, because `PowerPoint.ShapeType` spells it `group` and a
  // capitalised comparison counts every grouped chart as exposure —
  // which would have made the reading say the whole deck was at risk on
  // a round where nothing was.
  const kind = String(loadedValue(() => (old as unknown as { type?: string }).type) ?? "").toLowerCase();
  // AND IT HAS TO BE ABLE TO LEAVE SOMETHING BEHIND. Without this the
  // count was a false positive in every non-zero reading it has ever
  // produced: all NINE across 69 rounds came from `explode a degraded
  // picture`, always `atRisk=1, charts=1`, and always the same thing —
  // the second update replaces `pictured`, the single picture shape the
  // collapse just made. One shape, deleted by its own id, with nothing
  // behind it. Not `group`, no `partIds`, so it scored.
  //
  // `docs/ROUNDS.md` read those as "three at-risk charts, all with zero
  // growth — three is not five", i.e. three real exposures sampled and
  // found clean. Zero were. A chart that drew one shape cannot strand a
  // second one, so the honest count over this archive is 0 and the
  // stranding question is still waiting for its first sample.
  const couldStrand = estimateOfficeShapes(it.scene) > 1;
  if (kind && kind !== "group" && !it.target.partIds?.length && couldStrand) c.atRisk += 1;
  churn.set(it.target.slideId, c);
}

/** What `redrawChart`'s two halves are given for one chart. */
interface RedrawChart {
  it: UpdateItem;
  old: PowerPoint.Shape;
  parts: PowerPoint.Shape[];
  listedParts: (PowerPoint.Shape | undefined)[];
  partIds: string[];
  listedIds: string[];
  another: Set<string>;
  /** The config tag read when the chart was resolved: how many other shapes an unlisted chart had comes from it. */
  wasConfig: PowerPoint.Tag | undefined;
  frame: Frame;
  opts: InsertOptions;
  /** Index in `alive`. */
  i: number;
}

/** What a redraw's bookkeeping holds, shared by both halves. */
interface RedrawLedger {
  rendered: Grouping[];
  placed: Map<number, number>;
  wrecked: Set<number>;
  watching: boolean;
  churn: Map<string, SlideChurn>;
  zOrder: ZOrderPlan;
  /** Chart index to how many of its deleted shapes were still on the slide after the redraw. */
  notRemoved: Map<number, number>;
  /** Chart index to how many of the shapes its list named were left on the slide, listed and not its to delete. */
  keptOld: Map<number, number>;
  /** Charts whose delete the slide's listing behind it could not vouch for: the old chart may still be there. */
  unverified: Set<number>;
  /** Chart index to what its refused picture's rectangle left on the slide: a count, or "unknown" (`pictureLeftover`). */
  pictureLeft: Map<number, number | "unknown">;
  /** Chart index to the ids of a first attempt its repair replaced, which the host may still show late: watched at the very end. */
  lateWatch: Map<number, { slideId: string; ids: string[] }>;
  /** Charts drawn and waiting for the old one to go: what the second half needs of the first. */
  drawnFirst: Map<number, DrawnFirst>;
  /** Charts whose in-place write started and did not finish: what a failed redraw must read before it says anything of the old chart. */
  halves: Map<number, HalfWrite>;
}

/**
 * A chart an in-place write STARTED on and did not finish (`SeenOnTheSlide.writing`), with what the settle said of it before the
 * redraw and, once a failed redraw has been swept, what a second read said (`final`). The redraw's failure can claim "the old chart
 * is untouched" only when the LAST read proves it.
 */
interface HalfWrite {
  w: WriteStarted;
  reread: Reread;
  settled: Settled;
  final?: Settled;
}

/** Read the chart an in-place write stopped on, and bring it to one scene where the host answers (see `half-write.ts`). */
async function settleStoppedWrite(
  w: WriteStarted,
  entry: { it: UpdateItem; old: PowerPoint.Shape },
): Promise<HalfWrite> {
  const reread: Reread = async (context) => {
    const [fresh] = await resolveChartsToUpdate(context, [entry.it], new Set(), new Set());
    return fresh ? chartShapesOf(fresh) : undefined;
  };
  return { w, reread, settled: await settleHalfWrite(w, reread, true) };
}

/** What the first half of a redraw leaves for the second. */
interface DrawnFirst {
  drawn: PowerPoint.Shape[];
  /** The shapes of a first attempt the repair replaced: if the host shows them late, they are a second copy. */
  superseded: PowerPoint.Shape[];
  before: SlideFacts | undefined;
  after: SlideFacts | undefined;
  getSlide: SlideThunk;
}

const idOf = (s: PowerPoint.Shape): string | undefined => {
  const id = loadedValue(() => s.id);
  return typeof id === "string" && id ? id : undefined;
};

/** The draw was not whole on the slide, twice: the old chart is untouched and the new one's shapes are cleared. */
class DrawNotWhole extends Error {
  constructor(missing: number) {
    super(`PowerPoint did not keep ${missing} of the chart's shapes`);
  }
}

/**
 * HALF ONE OF A REDRAW: draw the new chart BESIDE the old one, and prove it whole.
 *
 * DRAW FIRST, DELETE AFTER (see `draw-first.ts`). The new chart is drawn at its place while the old one is still on the slide, then
 * a fresh context counts the slide: it must hold what it held plus what was drawn (`judgeDrawnWhole`). A batch the host answered and
 * never landed (PowerPoint for the web, 2026-12-23: "drew 40, matched 30") is missing for certain, and costs one repair: what landed
 * is removed and the chart drawn again once, in the same way. Whole, the chart goes on to be grouped and tagged and the old one is
 * removed by `removeOldChart`. Anything failing here (a stall, a Stop, a chart that is not whole twice) clears what was drawn and
 * leaves the OLD CHART UNTOUCHED: the failure is marked so, handed to `onFailed`, and returned so the batch can go on.
 * Returns undefined when the chart was drawn.
 */
async function drawNewChart(
  context: PowerPoint.RequestContext,
  chart: RedrawChart,
  ledger: RedrawLedger,
  onFailed: ((item: UpdateItem, err: unknown) => void) | undefined,
  half?: HalfWrite,
): Promise<unknown> {
  const { it, opts, i } = chart;
  const { rendered, placed, zOrder } = ledger;
  const slideId = it.target.slideId;
  const getSlide: SlideThunk = () => context.presentation.slides.getItemOrNullObject(slideId);
  /** Every shape this draw (and its one repair) queued, by attempt, for the sweep if it fails. */
  const attempts: PowerPoint.Shape[][] = [];
  const newAttempt = (): PowerPoint.Shape[] => {
    const a: PowerPoint.Shape[] = [];
    attempts.push(a);
    return a;
  };
  let before: SlideFacts | undefined;
  try {
    // A Stop that came while an in-place write was stalled ends the update here: no redraw over a chart that may be half written.
    if (half) throwIfStopped();
    // Where the chart sits in the slide's stack, read before anything changes (`z-order.ts`).
    await zOrder.remember(context, slideId, getSlide);
    before = await slideFactsHere(context, getSlide, "counting the slide before drawing the new chart");
    const drewAt = Date.now();
    let drawn = newAttempt();
    let created = await step("redrawing the chart's shapes", () =>
      renderShapesChunked(context, getSlide, it.scene, opts, undefined, drawn),
    );
    let { after, judged } = await readUntilNotMissing(slideId, before, drawn.map(idOf), it.target.shapeId);
    let superseded: PowerPoint.Shape[] = [];
    if (judged.verdict === "missing") {
      trace("draw", "the slide does not hold everything the draw added — clearing it and drawing once more", {
        chart: i,
        drew: drawn.length,
        missing: judged.missing,
        landed: judged.landedIds.length,
      });
      if (judged.landedIds.length) await sweepShapesById(slideId, judged.landedIds);
      before = await freshSlideFacts(slideId);
      // The first attempt may still land, late: remember what it was (see `clearLateCopies`).
      superseded = drawn;
      drawn = newAttempt();
      created = await step("redrawing the chart's shapes once more", () =>
        renderShapesChunked(context, getSlide, it.scene, opts, undefined, drawn),
      );
      ({ after, judged } = await readUntilNotMissing(slideId, before, drawn.map(idOf), it.target.shapeId));
      if (judged.verdict === "missing") throw new DrawNotWhole(judged.missing);
    }
    trace("draw", "drew the new chart beside the old one", {
      chart: i,
      ms: Date.now() - drewAt,
      shapes: drawn.length,
      whole: judged.verdict,
      drawing: estimateOfficeShapes(it.scene),
    });
    ledger.drawnFirst.set(i, { drawn, superseded, before, after, getSlide });
    placed.set(i, rendered.length);
    rendered.push({ getSlide, created, opts });
  } catch (err) {
    const failure = await abandonDraw(err, slideId, before?.ids, attempts.flat(), half);
    // A redraw that failed over a chart an in-place write had started on: the second read decided what the chart is.
    if (half?.final?.verdict === "new") {
      trace("draw", "the redraw failed, and the chart's shapes read as the new scene all the same", { index: i });
      return undefined;
    }
    trace("draw", "chart update failed mid-batch", {
      index: i,
      error: errorText(err),
      oldChart: half ? (half.final?.verdict ?? "unread") : "untouched",
    });
    onFailed?.(it, failure);
    return failure;
  }
  return undefined;
}

/** What the redraw route of one chart reads and fills, by index in `alive`. */
interface RedrawRoute {
  ledger: RedrawLedger;
  onFailed: ((item: UpdateItem, err: unknown) => void) | undefined;
  drawn: Map<number, ChartBox>;
  redraws: Map<number, RedrawChart>;
  keptSize: Map<number, { width: number; height: number }>;
  movedInPlace: Map<number, EditTarget>;
  landedInPlace: Set<number>;
}

/**
 * The redraw route for one chart the in-place route did not land: at the size the person gave the chart if they resized it, drawn first and
 * the old chart taken away after. Answers the failure, if there was one. A redraw that failed over a chart an in-place write had started
 * on, and whose second read found that write whole, is a success: the chart is counted as landed in place and nothing is returned.
 */
async function redrawChart(
  context: PowerPoint.RequestContext,
  c: {
    entry: ResolvedChart;
    i: number;
    frame: Frame;
    opts: InsertOptions;
    seen: SeenOnTheSlide;
    half: HalfWrite | undefined;
  },
  run: RedrawRoute,
): Promise<unknown> {
  const { entry, i, frame, seen, half } = c;
  let { opts } = c;
  // `entry.it` too, because the return below reads each chart's config from `alive` and the settle pass writes THAT one back if the tag
  // did not land.
  const kept = keepResizedSize(entry.it, seen);
  if (kept) {
    entry.it = kept.it;
    opts = redrawOptions(entry.it, frame);
    run.keptSize.set(i, kept.size);
  }
  const { it } = entry;
  run.drawn.set(i, drawnChartBox(frame, it.scene));
  const redraw: RedrawChart = { ...entry, it, frame, opts, i };
  run.redraws.set(i, redraw);
  const failure = await drawNewChart(context, redraw, run.ledger, run.onFailed, half);
  if (half?.final?.verdict !== "new") return failure;
  // The redraw failed and the second read found the in-place write whole: a success, not drawn again.
  for (const m of [run.drawn, run.redraws, run.keptSize, run.ledger.halves]) m.delete(i);
  if (half.final.landed !== it.target) run.movedInPlace.set(i, half.final.landed);
  run.landedInPlace.add(i);
  return undefined;
}

/**
 * A draw that failed or was stopped, with the old chart still whole: clear what it put on the slide (by id, and by the evidence
 * `identifyDrawDebris` weighs) and mark the failure "nothing was changed", with how many shapes may remain. Never throws.
 */
async function abandonDraw(
  err: unknown,
  slideId: string,
  before: Set<string> | undefined,
  drawn: PowerPoint.Shape[],
  half?: HalfWrite,
): Promise<unknown> {
  let mayRemain: number;
  let stayed = 0;
  try {
    const found = await identifyDrawDebris(slideId, before, drawn, isTimeout(err));
    const report = { unconfirmed: 0 };
    const swept = found.ids.length ? await sweepShapesById(slideId, found.ids, report) : 0;
    // What the slide still lists after the delete is THERE; what no answer vouches for, and what could not be named, "may" be.
    stayed = found.ids.length - swept - report.unconfirmed;
    mayRemain = report.unconfirmed + found.unidentified;
  } catch (sweepErr) {
    trace("draw", "clearing a failed draw's shapes failed too", { error: errorText(sweepErr) });
    mayRemain = drawn.length;
  }
  const untouched = markUntouched(err, { slideId, mayRemain, ...(stayed > 0 ? { stayed } : {}) });
  return half ? await judgeAfterFailedDraw(half, untouched, slideId) : untouched;
}

/**
 * "The old chart is untouched" is true of a redraw that failed only when no write had started on it. When one had, the chart is read
 * again, after the sweep, and what that read says is what the failure says: the old scene (untouched, proven), the new one (the
 * update landed after all), or neither (the chart may not match its data, `markMayNotMatch`). Never throws.
 */
async function judgeAfterFailedDraw(half: HalfWrite, failure: unknown, slideId: string): Promise<unknown> {
  const final = await settleHalfWrite(half.w, half.reread, false);
  half.final = final;
  if (final.verdict === "old" || final.verdict === "new") return failure;
  return markMayNotMatch(failure, { slideId, state: final.verdict, mayRemain: untouchedOf(failure)?.mayRemain ?? 0 });
}

/**
 * HALF TWO OF A REDRAW: the new chart is whole, grouped and tagged, so take the old one away, and check it is gone from a context of
 * its own. The delete is the last thing done to the slide: a host that does not answer it (or answers and rolls it back) leaves both
 * charts on the slide, and the note says which is the old one (`oldUnconfirmed`). Never throws.
 */
async function removeOldChart(
  context: PowerPoint.RequestContext,
  chart: RedrawChart,
  ledger: RedrawLedger,
  first: DrawnFirst,
  /** The new chart as the slide lists it now (its group, or its loose shapes): a listing that shows none of it is not the slide. */
  newIds: string[],
): Promise<void> {
  const { it, old, parts, listedParts, partIds, listedIds, another, i } = chart;
  const { watching, churn, zOrder, notRemoved, keptOld, unverified, pictureLeft, wrecked } = ledger;
  const slideId = it.target.slideId;
  const delStartedAt = Date.now();
  wrecked.add(i);
  const sibling = confirmedParts(parts, listedParts);
  // WHAT THIS UPDATE DELETES, by id: the anchor and the parts it judged its own. The new chart's place in the stack comes from these and
  // from nothing else (the raw list is deck content). Each id once.
  const deletedIds = [...new Set([it.target.shapeId, ...confirmedAt(parts, listedParts).map((k) => partIds[k])])];
  try {
    old.delete();
    for (const p of sibling) p.delete();
    await boundedSync(context, "deleting the chart being replaced");
  } catch (err) {
    unverified.add(i);
    trace("draw", "the delete of the old chart was not answered — both charts may be on the slide", {
      chart: i,
      error: errorText(err),
    });
    return;
  }
  trace("draw", "deleted the chart being replaced", {
    ms: Date.now() - delStartedAt,
    removed: 1 + sibling.length,
    drawing: estimateOfficeShapes(it.scene),
    slideId,
  });
  forgetShapesDrawnOn(slideId, replacedShapeCount(1 + sibling.length, estimateOfficeShapes(it.scene)));
  forgetNamedShape([it.target.shapeId]);
  if (watching) noteChurn(churn, it, old, 1 + sibling.length);
  // CHECKED GONE FROM A FRESH CONTEXT: a listing taken in the deleting context is cold (empty for seconds on the web host), and said
  // "10 of its shapes could not be removed" over a slide that held none. A shape still named by a listing is there; "gone" needs a whole one.
  // PATIENT, on the draw's own schedule: one early read that still lists a delete is not "the host ignored it" (trace h2). A Stop ends the
  // wait and leaves the old chart "unverified" (it may remain), never "could not be removed".
  const read = await readUntilGone(slideId, deletedIds, (left) => sweepShapesById(slideId, left));
  const now = read.facts;
  const stayed = read.stopped ? undefined : read.left;
  // A listing that does not show the NEW chart, which is on the slide, cannot be the whole slide (a hollow or empty answer agrees with
  // its own empty count): it proves nothing about the old one.
  const believed = !!now?.whole && (!newIds.length || newIds.some((id) => now!.ids!.has(id)));
  if (stayed === undefined || (!believed && stayed.length < deletedIds.length)) unverified.add(i);
  if (stayed?.length) notRemoved.set(i, stayed.length);
  const stray = pictureLeftover(first.drawn, first.before?.whole ? first.before.ids : undefined);
  if (stray) pictureLeft.set(i, stray);
  const among = believed && now?.ids ? listedIds.filter((id) => now!.ids!.has(id)) : undefined;
  const kept = shapesKeptOnTheSlide(among, { fallback: it.target.partIds ?? [], deletedIds, another });
  if (kept) keptOld.set(i, kept);
  zOrder.replacedChart(i, slideId, deletedIds);
  // A first attempt the host shows late would be a second copy of the chart: watched by the ids it was answered with, at the very end of
  // the update (`clearLateCopies`), after every other sync that could carry it onto the slide.
  const ids = first.superseded.flatMap((sh) => idOf(sh) ?? []);
  if (ids.length) ledger.lateWatch.set(i, { slideId, ids });
}

/**
 * Remove the shapes of a first attempt that landed AFTER its repair drew the chart again, and say how many could not be removed. The
 * host may show them seconds late (`settleTiming.late`), so the slide is read, patiently, for them, and each one listed is deleted. Then
 * the slide is read until a read finds none (a copy can show up on the very read that checks): what is still listed after the last
 * delete is a second copy that stays. 0 when there was no late copy or it went. Never throws.
 */
async function clearLateCopies(slideId: string, ids: string[]): Promise<number> {
  let stuck = 0;
  const present = async (): Promise<string[] | undefined> => {
    const facts = await freshSlideFacts(slideId);
    return facts?.ids ? ids.filter((id) => facts.ids!.has(id)) : undefined;
  };
  try {
    for (const ms of [...settleTiming.late, ...settleTiming.late.slice(0, 1), ...settleTiming.late.slice(0, 1)]) {
      await pauseMs(ms);
      const found = await present();
      if (!found?.length) continue;
      await sweepShapesById(slideId, found);
      trace("draw", "a late copy of the first draw appeared — removed it", { shapes: found.length });
    }
    // Checked, and removed again if it came in on the check itself.
    for (let round = 0; round < 3; round++) {
      const found = await present();
      stuck = found?.length ?? 0;
      if (!stuck) break;
      await sweepShapesById(slideId, found!);
    }
    if (stuck) stuck = (await present())?.length ?? stuck;
  } catch (err) {
    trace("draw", "watching for a late copy failed", { error: errorText(err) });
  }
  if (stuck) trace("draw", "a second copy of the chart stays on the slide", { shapes: stuck });
  return stuck;
}

/** The very end of an update: for every chart whose repair replaced a first attempt, look for it, remove it, and say what stays. */
async function watchForLateCopies(
  targets: EditTarget[],
  watch: Map<number, { slideId: string; ids: string[] }>,
): Promise<void> {
  for (const [i, w] of watch) {
    const stuck = await clearLateCopies(w.slideId, w.ids);
    if (stuck && targets[i]) targets[i] = { ...targets[i], secondCopy: stuck };
  }
}

/**
 * What the old chart (and the new one's loose shapes) left on the slide after a redraw, as fields of the answer.
 * ONE place for every return of `updatedTargetsFor`: the branch whose new shape could not be read back used to return
 * before these were worked out, so an old chart that stayed under its redraw was never named. See `parts-list-kept.ts`.
 */
function leftoversOf(c: {
  it: UpdateItem;
  old: ResolvedChart["old"];
  wasConfig: ResolvedChart["wasConfig"];
  ri: number | undefined;
  tagged: Awaited<ReturnType<typeof groupAndTagAll>>;
  keptOld: number | undefined;
  notRemoved: number | undefined;
  /** The listed ids that provably belong to another chart (`ResolvedChart.another`). */
  another: ReadonlySet<string>;
  /** The delete's verifying listing was short: whether the old chart is gone is not known. */
  unverified: boolean;
  /** What the host's refused picture left on the slide (`pictureLeftover`). */
  pictureLeft: number | "unknown" | undefined;
}): Partial<EditTarget> {
  const { it, old, wasConfig, ri, tagged, keptOld, notRemoved } = c;
  // Redrawn, and an ungrouped chart with no list of parts: only its anchor could be deleted.
  // A delete that was not verified (the listing behind it was short) may not have happened at all: the old chart may still be on the
  // slide, and a number counted on the assumption that it did is not known to be right. Said once, as "may still be there".
  const estimated =
    ri === undefined || c.unverified ? undefined : unlistedOldShapes({ target: it.target, old, config: wasConfig });
  // The old chart's own loose shapes (a group that held only a subset) are not on any list: the target it was
  // handed carries how many there were, and the redraw replaced the group and nothing else. A chart that was
  // never grouped carries a count too, but those shapes ARE on its list, so `unlistedLoose` gives 0 for it.
  const loose = ri === undefined ? 0 : unlistedLoose(it.target);
  const leftKept = (ri === undefined || c.unverified ? 0 : (keptOld ?? 0)) + loose;
  // The estimate stands in for a list the chart does not have. When the slide's own listing counted old shapes the
  // list named and the redraw left (`leftKept`), those ARE the shapes the estimate guesses at (a redraw that failed
  // before the delete lands leaves them all): saying both made the pane sum them and report twice what is there.
  const leftBehind = leftKept ? undefined : estimated;
  // Redrawn, and the list it carried was another chart's (a Ctrl+D copy's): its own other shapes were never listed, so none
  // was taken and none can be counted. Said as "some may still be on the slide", with no number.
  const listIsNotItsOwn = ri !== undefined && (c.unverified || listIsAnothers(it.target.partIds, c.another));
  const newTag = ri === undefined ? undefined : tagged[ri];
  const newLoose = newTag?.loose;
  return {
    ...(typeof leftBehind === "number" ? { leftBehind } : {}),
    ...(leftKept ? { leftKept } : {}),
    ...(leftBehind === LEFT_BEHIND_UNKNOWN || listIsNotItsOwn ? { leftBehindUnknown: true as const } : {}),
    ...(ri !== undefined && c.unverified ? { oldUnconfirmed: true as const } : {}),
    // The new chart's own shapes the group did not take: the same sentence the insert says.
    ...(newLoose ? { looseShapes: newLoose } : {}),
    ...(newLoose && newTag?.looseUngrouped ? { looseUngrouped: true as const } : {}),
    // The old chart is still on the slide under this one: the delete was ignored.
    ...(notRemoved ? { oldNotRemoved: notRemoved } : {}),
    ...(c.pictureLeft === "unknown" ? { pictureLeftUnknown: true as const } : {}),
    ...(typeof c.pictureLeft === "number" && c.pictureLeft > 0 ? { pictureLeft: c.pictureLeft } : {}),
  };
}

/**
 * Step 6 of an update: the NEW target of every chart that survived the resolve,
 * in `alive` order, with the bookkeeping the settle and the per-item answer need.
 */
function updatedTargetsFor(
  alive: ResolvedChart[],
  tagged: Awaited<ReturnType<typeof groupAndTagAll>>,
  run: {
    placed: Map<number, number>;
    wrecked: Set<number>;
    landedInPlace: Set<number>;
    movedInPlace: Map<number, EditTarget>;
    keptSize: Map<number, { width: number; height: number }>;
    /** Each returned target's own `tagData`, in the SAME index space as the result. */
    planned: (string | undefined)[];
    /** Which chart ASKED about each returned target answers for. */
    touchedAs: Map<number, number>;
    /** Charts that reached the slide and came back with NO tagged target. */
    untargeted: Set<number>;
    /** Charts whose config tag add was accepted but never confirmed, so not refused (see `afterSettle`). */
    unconfirmed: Set<number>;
    /** How many shapes of each chart's old drawing the delete left on the slide. */
    notRemoved: Map<number, number>;
    /** How many shapes of each chart's parts list the update kept (not provably its own) and that are still there. */
    keptOld: Map<number, number>;
    unverified: Set<number>;
    pictureLeft: Map<number, number | "unknown">;
  },
): EditTarget[] {
  const {
    placed,
    wrecked,
    landedInPlace,
    movedInPlace,
    keptSize,
    planned,
    touchedAs,
    untargeted,
    unconfirmed,
    notRemoved,
    keptOld,
    unverified,
    pictureLeft,
  } = run;
  // 6. Hand back the NEW targets. An update replaces every shape, so the
  //    caller's target is dead as soon as this returns: the pane used to keep
  //    the old one, and its next update resolved a shape id that no longer
  //    existed, was filtered out as "the user deleted this chart", and did
  //    nothing at all — silently. Auto-update died the same way after its
  //    first push. Returning the new target is what lets a caller stay live.
  return alive.map(({ it, at, k, old, wasConfig, another }, i) => {
    // The config THIS entry's chart carries, captured here and nowhere else.
    //
    // The settle plan below used to read `items[i]`, and `i` counts `alive`,
    // not `items` — `alive` is what survives the live-slide and live-shape
    // filters. Drop one item and every later pair is off by one, so the
    // settle wrote chart N's POWERCHART_CONFIG onto chart N+1's shape, then
    // returned true, which cleared `lost` and reported the chart fully
    // re-editable. The user opens a good chart, gets someone else's data, and
    // the next Update writes it in. That is precisely what
    // `settleByCollectionRead`'s own header forbids, reached from the far side.
    //
    // Both triggers are ordinary on the web host: the user deletes one chart
    // and runs Same Scale (the `alive` filter drops it), or the host declines
    // to resolve one shape with the 5010 this repo has logged 66 times in a
    // single run.
    planned[i] = it.opts?.tagData;
    // TOUCHED means written: landed in place, or its old shapes are committed
    // gone — `wrecked` holds a redraw that finished as well as one that failed.
    // A chart a Stop came before, or whose redraw failed before the delete
    // committed, is in neither, and its entry below is the target it went in with.
    if (landedInPlace.has(i) || wrecked.has(i)) touchedAs.set(i, k);
    const stayed = movedInPlace.get(i);
    if (stayed) return stayed;
    // Through `placed`, never by position: a chart that failed above is
    // absent from `rendered`, so `tagged` is shorter than `alive` and
    // indexing it directly would hand every chart after the failure the
    // NEXT chart's shape id — an edit target pointing at somebody else's
    // chart, which the next update would then overwrite.
    const ri = placed.get(i);
    if (ri !== undefined && tagged[ri]?.tagUnconfirmed) unconfirmed.add(i);
    const t = ri === undefined ? undefined : tagged[ri]?.target;
    // No id for the new shape. The caller's old target is the only thing left
    // to hand back, and its `shapeId` names the shape THIS CALL DELETED — so
    // it comes back marked spent. Returning it bare was a trap: the pane kept
    // it as the live edit target and printed "Done." in green, and the next
    // push resolved a dead id, was filtered out as "the user deleted this
    // chart", and told them their chart was gone. There is no correct id here
    // — the new one was never read back — so the signal is the fix, not the
    // value.
    //
    // `wrecked` is what keeps this honest. A chart the stop broke out BEFORE
    // still has its shapes and its target; only one whose delete committed has
    // lost them. An existing test caught a version of this that marked both.
    //
    // The OLD chart's leftovers are said on this answer too: a redraw whose new shape could not be read back still
    // left the old chart's other shapes on the slide, and the pane reads them off whichever target comes back.
    const leftover = leftoversOf({
      it,
      old,
      wasConfig,
      ri,
      tagged,
      keptOld: keptOld.get(i),
      notRemoved: notRemoved.get(i),
      another,
      unverified: unverified.has(i),
      pictureLeft: pictureLeft.get(i),
    });
    if (!t) {
      const back = targetWithNoTagResult(it.target, { drew: placed.has(i), wrecked: wrecked.has(i) });
      if (back.lost === "no-config") untargeted.add(i);
      return Object.keys(leftover).length ? { ...back, ...leftover } : back;
    }
    // The origin this pass actually rendered at, paired with where the tagged
    // shape landed — the same (origin, anchor) contract groupAndTagAll wrote to
    // the tag, so the caller's in-memory target and the on-slide tag agree.
    return {
      slideId: it.target.slideId,
      shapeId: t.id,
      left: t.left,
      top: t.top,
      partIds: ri === undefined ? undefined : tagged[ri]?.partIds,
      // The new anchor's own nonce, never the old one's: the old anchor is gone.
      ...(ri !== undefined && tagged[ri]?.nonce ? { nonce: tagged[ri]!.nonce } : {}),
      origin: { ...frameOriginAt(it.target, at), anchorLeft: t.left, anchorTop: t.top },
      // Redrawn and located, but the config tag did not land — so the chart is
      // on the slide and cannot be re-opened. Same signal the insert path
      // carries, for the same reason.
      ...(ri !== undefined && tagged[ri]?.tagged ? {} : { lost: "no-config" as const }),
      // The size the caller's own copy of the config has to take over, or its
      // next edit is built at the old one. Absent unless the person resized.
      ...(keptSize.has(i) ? { size: keptSize.get(i) } : {}),
      // The old shapes nobody listed stay on the slide; the pane says so. See `parts-list-kept.ts`.
      ...leftover,
    };
  });
}

/**
 * Steps 4-6 of an update, once every chart is drawn BESIDE its old one: group and tag the new charts (one sync each, however many),
 * and only then take the old ones away. A refusal while grouping clears the new shapes and leaves every old chart as it was.
 */
async function groupThenRemoveOld(
  context: PowerPoint.RequestContext,
  ledger: RedrawLedger,
  redraws: Map<number, RedrawChart>,
): Promise<Awaited<ReturnType<typeof groupAndTagAll>>> {
  const { rendered } = ledger;
  // 4-5. Group, then tag — one sync each, however many charts. The OLD charts are all still on the slide: a refusal here
  //    clears the new shapes and leaves them as they were.
  let tagged: Awaited<ReturnType<typeof groupAndTagAll>>;
  try {
    tagged = await step("grouping and tagging the redrawn charts", () =>
      groupAndTagAll(
        context,
        // An update redraws every shape, so the same multi-batch staleness that
        // costs a fresh insert its group costs an edit its group too.
        rendered.map((r) => ({ ...r, refreshShapes: r.refreshShapes || needsPreGroupRefresh(r.created, r.opts) })),
      ),
    );
  } catch (err) {
    let failure: unknown = err;
    for (const [i, first] of ledger.drawnFirst) {
      const slideId = redraws.get(i)!.it.target.slideId;
      failure = await abandonDraw(err, slideId, first.before?.ids, first.drawn, ledger.halves.get(i));
    }
    throw failure;
  }
  // 6. The new charts are whole, grouped and tagged. NOW the old ones go, each checked gone from a context of its own.
  for (const [i, first] of ledger.drawnFirst) {
    const ri = ledger.placed.get(i);
    const group = ri === undefined ? undefined : tagged[ri]?.target?.id;
    const newIds = group ? [group] : first.drawn.flatMap((sh) => idOf(sh) ?? []);
    await removeOldChart(context, redraws.get(i)!, ledger, first, newIds);
  }

  return tagged;
}

/**
 * Replace SSF charts in place — see the block above `UpdateWreckage` for the
 * batching and the failure contract. Answers `UpdatedTargets`: the targets of the
 * charts it resolved, and, in `perItem`, one answer for every chart asked.
 */
export async function updateChartsInSlides(
  asked: { scene: Scene; target: EditTarget; opts?: InsertOptions }[],
  onFailed?: (item: { scene: Scene; target: EditTarget; opts?: InsertOptions }, err: unknown) => void,
): Promise<UpdatedTargets> {
  // `EditTarget.size` is an ANSWER and never a question. A caller hands back the
  // target its last update returned, so one that carries a size would be echoed
  // by every path that returns the target it was given (an in-place edit, a
  // chart the host never resolved), and the pane would take over, after an edit
  // that resized nothing, a size it had since changed.
  // BEFORE ANY HOST CALL: a scene no slide can hold is refused with the chart that is there untouched. See `scene-limit.ts`.
  for (const it of asked) assertDrawable(it.scene);
  const items = asked.map((it) => (hasAnAnswer(it.target) ? { ...it, target: withoutSize(it.target) } : it));
  if (!items.length) return withPerItemAnswer([], new Map(), 0);
  for (const it of items) slidesWithALostChart.delete(it.target.slideId);
  // A REFUSAL IN AN EARLIER BATCH SAYS NOTHING ABOUT THIS ONE — see
  // `forgetGroupReadRefusal`. Latched for the session, one refusal turned every
  // later update in the round into a redraw: 46 of them across the last 25
  // rounds, against 0 before the latch fired.
  forgetGroupReadRefusal();
  /**
   * Charts that reached the slide and came back with NO tagged target.
   *
   * Their `shapeId` is the caller's old one, naming a shape this call deleted,
   * so the settle must not be handed it — `settleAndTagChart` would resolve a
   * dead id and give up without ever trying the collection it could still have
   * searched. Tracked by index because that is the only thing left that
   * identifies them.
   */
  const untargeted = new Set<number>();
  const unconfirmed = new Set<number>();
  /** Where each redrawn chart was drawn, by index in `alive`: all the settle has to tell it from a bystander by name. */
  const drawn = new Map<number, ChartBox>();
  /**
   * The orphan instrument's before-reading, and what each slide churned.
   *
   * Only under verbose tracing, which every round turns on and no ordinary user
   * ever does — it costs one extra context, and an instrument that taxed every
   * edit in the product to answer a question about the host would not deserve
   * to ship. See `reportOrphanedShapes`.
   */
  const watching = tracing();
  const countsBefore = await countsWhenTracing(watching, items);
  const churn = new Map<string, SlideChurn>();
  /**
   * Each returned target's own `tagData`, in the SAME index space as `updated`.
   *
   * `items` is not that space. See where this is filled, inside the map below.
   */
  const planned: (string | undefined)[] = [];
  /**
   * Which chart ASKED about each returned target answers for, and only for the
   * charts this call touched — the key is an index in `updated`, the same space
   * as `planned`, and the value an index in `items`. See `withPerItemAnswer`.
   */
  const touchedAs = new Map<number, number>();
  /** The charts (by place in what was asked) the host could not be asked about: see `UpdatedTargets.unconfirmed`. */
  const [unproven, noConfig] = [new Set<number>(), new Set<number>()];
  const lateWatch = new Map<number, { slideId: string; ids: string[] }>();
  const updated = await ppRun(async (context) => {
    for (const s of [unproven, noConfig, lateWatch]) s.clear();
    const alive = await resolveChartsToUpdate(context, items, unproven, noConfig);
    if (!alive.length) return [];

    // 2-3. Per chart: drop its old shapes, then redraw it. Both, before moving
    //    to the next chart.
    //
    //    Deleting every chart's old shapes up front was one sync cheaper and a
    //    great deal worse. Those deletes COMMIT; the redraws then run one at a
    //    time, and a single stalled redraw rejected the whole PowerPoint.run —
    //    leaving every chart after it in the batch blank, its old shapes gone
    //    and its new ones never queued. Same Scale runs across the whole deck
    //    and necessarily includes the chart on the visible slide, which is the
    //    one documented condition that reliably stalls a redraw. So the cheap
    //    ordering turned one slow chart into a deck-wide wipe.
    //
    //    Deleting per chart costs one extra sync each (against the many
    //    `renderShapesChunked` already spends) and bounds the damage to the
    //    chart that actually failed: the ones after it are still untouched.
    //
    //    Siblings go with it: deleting only the tagged shape of an ungrouped
    //    chart leaves the rest of it on the slide, under the redraw.
    //
    //    The redraw itself is batched. One of these charts is on the slide the
    //    user is looking at, and a live canvas will not take a whole chart in
    //    one sync — so the batching is not an optimisation here, it is the only
    //    way the shapes arrive at all. Per chart, because a chart's shapes must
    //    all reach the same slide.
    const rendered: Grouping[] = [];
    const zOrder = new ZOrderPlan();
    /** Index in `alive` → index in `rendered`. Absent means that chart failed. */
    const placed = new Map<number, number>();
    /**
     * Charts whose OLD shapes are committed gone.
     *
     * The difference between "this target is stale" and "this target is
     * untouched", and the two are not interchangeable. A stop taken before a
     * chart's delete costs it nothing — its shapes are still on the slide and
     * its target still names them — while a chart whose delete committed and
     * whose redraw then failed has a target pointing at nothing. Marking both
     * as lost would tell the user their chart had gone when the stop had in
     * fact protected it, which is the opposite of the truth.
     */
    const wrecked = new Set<number>();
    const notRemoved = new Map<number, number>();
    const keptOld = new Map<number, number>();
    const unverified = new Set<number>();
    const pictureLeft = new Map<number, number | "unknown">();
    let firstFailure: unknown;
    /**
     * CHARTS THAT LANDED WITHOUT BEING REDRAWN, which `rendered` cannot count.
     *
     * Two success routes run through this loop. `tryInPlaceUpdate` writes only
     * the changed shapes, syncs them, rewrites the tags and `continue`s — it
     * deliberately never touches `rendered`, because those shapes already exist
     * and must not be handed to `groupAndTagAll`, and because `placed` is keyed
     * on `rendered.length`. The redraw route deletes, draws and pushes.
     *
     * The "did anything land?" test below counted only the second, so a batch
     * where every REDRAWN chart failed while at least one landed in place had
     * `rendered.length === 0` and threw — reporting total failure over work
     * that had already committed. That is the ordinary shape of a Same Scale
     * run: the archive measures 14.5% redrawn, so in-place is the majority and
     * the redrawn minority stalling is exactly what its error handling is for.
     *
     * Two costs, the second worse than the wrong message. `doSameScale` has no
     * try/catch, so the throw reaches `guard()` and the pane says "Failed: …"
     * while N-1 charts carry the new scale. And it jumps PAST the wreckage
     * sweep: `onFailed` has already collected the stalled chart's stray ids,
     * but `deleteShapesById` runs after the awaited call, so the half-drawn
     * chart is left on the slide. That is the regression the test "tells the
     * caller what EVERY stalled chart destroyed" exists to prevent, arriving
     * through a different door.
     *
     * Their indices in `alive` rather than a count, because the per-chart answer
     * has to know WHICH landed: an edit that moved nothing is handed back as the
     * target it went in with, which is also what a chart a Stop came before is
     * handed back as. See `withPerItemAnswer`.
     */
    const landedInPlace = new Set<number>();
    /**
     * The targets in-place landings hand back that are NOT the caller's own, by
     * index in `alive` — the same index `placed` uses. An edit that moved the
     * chart's corner returns its target with the corner it left
     * (`cornerAfterEdit`); one that moved nothing is absent and takes the
     * fall-through at the return, as it always has.
     */
    const movedInPlace = new Map<number, EditTarget>();
    /** The size each chart was redrawn at when it is the person's resize (`keepResizedSize`), by index in `alive`. */
    const keptSize = new Map<number, { width: number; height: number }>();
    const redraws = new Map<number, RedrawChart>();
    const ledger: RedrawLedger = {
      rendered,
      placed,
      wrecked,
      watching,
      churn,
      zOrder,
      notRemoved,
      keptOld,
      unverified,
      pictureLeft,
      lateWatch,
      drawnFirst: new Map(),
      halves: new Map(),
    };
    const route = { ledger, onFailed, drawn, redraws, keptSize, movedInPlace, landedInPlace };
    for (const [i, entry] of alive.entries()) {
      // Stop BEFORE this chart's delete, and break rather than throw. Every
      // chart past here is still whole — untouched old shapes, nothing queued —
      // so the cheapest, safest stop in the whole add-in is the one taken at
      // this line. The charts already redrawn keep their new targets; the rest
      // keep their old ones, which is exactly what the return below does for a
      // chart that was never reached.
      if (isStopRequested()) break;
      const { at } = entry;
      const { it } = entry;
      const frame = frameOriginAt(it.target, at);
      const opts = redrawOptions(it, frame);
      // Re-acquired per batch, always. The comment here used to say "an
      // existing slide's proxy is stable across syncs — hold it. Only a
      // freshly-added slide needs a per-batch fresh proxy", and every word of
      // that is true except the assumption underneath it: that this path only
      // ever edits slides the user has had for a while.
      //
      // It does not. The demo deck's slides are added minutes before someone
      // edits a chart on one, and the self-test's `same scale` scenario updates
      // charts on slides the battery itself has just inserted. On PowerPoint
      // web that is the one case a held by-id handle refuses — `GeneralException`
      // at `SlideCollection.getItem`, thrown out of the whole update rather than
      // degraded — and it is why editing a chart worked in every test and every
      // hand-check: those all used a slide that was already in the deck.
      //
      // A fresh by-id resolve costs nothing and works on both kinds of slide;
      // the host probe's `shape-add-fresh-slide-proxy` says yes and
      // `shape-add-held-slide-proxy` threw.
      // Write only what changed, when that is provably the same thing as
      // redrawing. Before the delete, so a refusal costs nothing: nothing has
      // been removed yet and the loop below does the whole job as it always
      // has. See `tryInPlaceUpdate` for every reason it says no.
      const seen: SeenOnTheSlide = {};
      const landed = entry.partsApart ? false : await tryInPlaceUpdate(context, entry, opts, seen);
      // THE CHART MAY BE HALF WRITTEN: an in-place write that started and did not finish is read back before anything else is done to
      // it, and finished or restored where the host answers. Whole at the new scene, it is a success and needs no redraw.
      const half = !landed && seen.writing ? await settleStoppedWrite(seen.writing, entry) : undefined;
      const done = landed || (half?.settled.verdict === "new" ? half.settled.landed : undefined);
      if (done) {
        // Counted, NOT pushed into `rendered`. See `landedInPlace`: pushing it
        // would hand `groupAndTagAll` a chart whose shapes it never drew, and
        // shift every later chart's `placed` index onto another chart's ids.
        if (done !== it.target) movedInPlace.set(i, done);
        landedInPlace.add(i);
        continue;
      }
      if (half) ledger.halves.set(i, half);
      const failure = await redrawChart(context, { entry, i, frame, opts, seen, half }, route);
      if (firstFailure === undefined) firstFailure = failure;
    }
    // Nothing landed AT ALL — no redraw finished and no chart updated in place.
    // That is the single-chart case, and its caller recovers by catching;
    // swallowing it would strand `updateChartResilient` on layer 1 with a chart
    // it just deleted. `landedInPlace` is what stops a partly-successful batch
    // taking this exit: with one item a chart cannot both land in place and
    // fail, so the single-chart contract is untouched.
    if (!rendered.length && !landedInPlace.size && firstFailure !== undefined) throw firstFailure;

    const tagged = await groupThenRemoveOld(context, ledger, redraws);

    await zOrder.finish(context, placed, tagged);

    const result = updatedTargetsFor(alive, tagged, {
      placed,
      wrecked,
      landedInPlace,
      movedInPlace,
      keptSize,
      planned,
      touchedAs,
      untargeted,
      unconfirmed,
      notRemoved,
      keptOld,
      unverified,
      pictureLeft,
    });
    // LAST, in the run's own context (no context is added to an update), and best effort: nothing it does can change what the update returns.
    await tidyBindings(context, bindingChores(alive, landedInPlace, placed));
    return result;
  });
  // OUTSIDE THE RUN, so the count is settled: one taken inside would be the
  // context's own stale view of a slide it has just been adding to.
  if (watching && churn.size) {
    const after = await slideShapeCounts([...churn.keys()], true);
    reportOrphanedShapes(countsBefore, after.counts, churn, after.unsettled);
  }

  // Outside the run, for the reason the insert path is: the context that could
  // not write the tag cannot write it now either.
  const untagged = chartsToSettle(updated, planned, untargeted, drawn);
  /**
   * Every chart this batch can still call re-editable — see `namedShape`.
   *
   * ONE site, at the return, rather than at each tag write. There are five write
   * sites in this file and instrumenting them one at a time missed two: the
   * in-place route and the settle route, which between them are most of what a
   * round actually does. The bar here is the one the CALLER uses — `lost` unset
   * means the config tag is on that shape — so a route added later is covered
   * without anyone remembering to come back.
   */
  // The per-chart answer is attached to what the settle leaves, not to what the
  // run returned: a settle that lands changes the target it answers with.
  const answer = (ts: EditTarget[]) => withPerItemAnswer(recordNamed(ts), touchedAs, items.length, unproven, noConfig);
  return answer(await finishedTargets(updated, untagged, { untargeted, unconfirmed }, lateWatch));
}

/** What a chart's binding is looked up by. */
const anchorOf = (t: EditTarget): AnchorRef => ({ slideId: t.slideId, shapeId: t.shapeId, nonce: t.nonce });

/** Bind a legacy chart that was updated in place (its anchor stays); release the binding of an anchor a redraw replaced. */
function bindingChores(alive: { it: { target: EditTarget } }[], inPlace: Set<number>, redrawn: Map<number, number>) {
  return {
    bind: alive.filter((e, i) => inPlace.has(i) && !e.it.target.nonce).map((e) => anchorOf(e.it.target)),
    release: alive.filter((_, i) => redrawn.has(i)).map((e) => anchorOf(e.it.target)),
  };
}

/** The orphan instrument's before-reading: each item's slide's shape count, only while tracing. */
async function countsWhenTracing(watching: boolean, items: { target: EditTarget }[]): Promise<Map<string, number>> {
  if (!watching) return new Map<string, number>();
  return (await slideShapeCounts(items.map((i) => i.target.slideId))).counts;
}

function recordNamed(ts: EditTarget[]): EditTarget[] {
  for (const t of ts) if (!t.lost) rememberNamedShape(t.slideId, t.shapeId);
  return ts;
}

/** The very end of an update: the settle's targets, then the watch for a first draw the host shows late. */
async function finishedTargets(
  updated: EditTarget[],
  untagged: ReturnType<typeof chartsToSettle>,
  k: { untargeted: Set<number>; unconfirmed: Set<number> },
  lateWatch: Map<number, { slideId: string; ids: string[] }>,
): Promise<EditTarget[]> {
  const final = untagged.length ? await settledTargets(updated, untagged, k) : updated;
  await watchForLateCopies(final, lateWatch);
  return final;
}

/** The tail of an update: settle the config tags the drawing context lost, and answer each chart's target as the settle left it. */
async function settledTargets(
  updated: EditTarget[],
  untagged: ReturnType<typeof chartsToSettle>,
  k: { untargeted: Set<number>; unconfirmed: Set<number> },
): Promise<EditTarget[]> {
  const blind = new Set<string>();
  const nonces = new Map<string, string>();
  const unanswered = new Set<string>();
  const settledIds = await settleUntaggedCharts(untagged, blind, nonces, unanswered);
  // Per chart, by INDEX: a run where one settle landed and another did not must
  // not report both as re-editable, and the pane reads `lost` per target. Shape
  // id cannot do this job — the charts that most need the settle are exactly
  // the ones with no id to be keyed by.
  const settled = updated.map((t, i) =>
    afterSettle(t, settleFacts(i, { settledIds, ...k, blind, nonces, unanswered })),
  );
  // The settle wrote the config (and a nonce) alone; an ungrouped chart's list of parts rode the refused tag sync.
  return keepSettledPartsListed(updated, settled);
}

/** What the run knows about chart `i` that `afterSettle` needs: the settle's answer and how its config write ended. */
function settleFacts(
  i: number,
  k: {
    settledIds: Set<string>;
    untargeted: Set<number>;
    blind: Set<string>;
    /** Charts the settle sent a config write for that the host never answered: it may have landed. */
    unanswered: Set<string>;
    unconfirmed: Set<number>;
    nonces: Map<string, string>;
  },
): Parameters<typeof afterSettle>[1] {
  return {
    settled: k.settledIds.has(String(i)),
    untargeted: k.untargeted.has(i),
    blind: k.blind.has(String(i)),
    nonce: k.nonces.get(String(i)),
    // Refused unless its add was accepted and only the readback failed (`GroupingRun.unconfirmed`).
    refused: !k.unconfirmed.has(i) && !k.unanswered.has(String(i)),
  };
}

/**
 * What a target is worth once the settle has had its turn.
 *
 * A settle that lands puts the config back on the slide, so the chart IS
 * re-editable again and `no-config` should go. That is what this did — and it
 * stripped the marker without asking whether the target it was clearing still
 * NAMED anything.
 *
 * For a chart whose new shapes were never read back, `shapeId` names the shape
 * THIS call deleted; `untargeted` is the set of exactly those. Handing one back
 * bare is the trap the update path already documents twenty lines up: the pane
 * keeps it as the live edit target and prints "Done." in green, and the next
 * push resolves a dead id, is filtered out as "the user deleted this chart",
 * and tells them their chart is gone. The settle succeeding made that WORSE,
 * because it is the one path that cleared the marker protecting against it.
 *
 * `unknown-shape` is the honest answer and the pane already says the right
 * thing for it — "PowerPoint would not say where the new chart landed … click
 * the chart and press Edit it to carry on" — which is now true rather than
 * pessimistic: the config did land, so clicking the chart works.
 *
 * A settle that did NOT land has two kinds of answer. Its look at the slide was whole and the chart was not on it, so the config is
 * not there and `no-config` stands. Or its look was blind (empty, short, hollow: `blind`), and then nothing says the config is
 * missing: the drawing context's tag write is reported failed when its readback was refused, and the tag had landed anyway (the deck
 * scan found the new config, while the pane said "no longer editable ... Undo"). That one is `unknown-shape`, the same honest
 * "click the chart and press Edit it", and it never writes onto a shape found this way.
 *
 * But only where the write was not REFUSED (`refused`; false for a chart whose config add the drawing context accepted and only
 * its readback failed, `GroupingRun.unconfirmed`). A write the host rejected (the add threw, or the sync carrying it was rejected)
 * left no config anywhere, so a blind look proves nothing either way and `no-config` stands: Edit would find nothing.
 */
export function afterSettle(
  t: EditTarget,
  o: { settled: boolean; untargeted: boolean; blind?: boolean; refused?: boolean; nonce?: string },
): EditTarget {
  if (t.lost !== "no-config") return t;
  if (!o.settled) return o.blind && !o.refused ? { ...t, lost: "unknown-shape" } : t;
  if (o.untargeted) return { ...t, lost: "unknown-shape" };
  const { lost: _lost, ...ok } = t;
  // The settle wrote a nonce with the config, on the anchor the target names: it carries it, so a later id reuse is told apart.
  return o.nonce ? { ...ok, nonce: o.nonce } : ok;
}

/**
 * The options one chart's redraw is drawn with: the caller's own, and the four
 * things only the batch knows. One reader for the first attempt and for the
 * redraw that keeps a resized chart's size, which has a different scene to
 * fingerprint and the same frame to land on.
 */
function redrawOptions(it: { scene: Scene; target: EditTarget; opts?: InsertOptions }, frame: Frame): InsertOptions {
  return {
    ...it.opts,
    // Which slide this redraw is aimed at. Read ONLY by the per-slide shape
    // counter in the trace — the slide itself comes from the redraw loop's
    // `getSlide`, and must go on doing so: `getTargetSlide`, the other reader
    // of this field, resolves by `slides.getItem(id)`, which this host refuses
    // for any slide a run has just added.
    //
    // Absent until now, so the counter pooled every chart in a deck-wide
    // rescale under one `(visible)` key and reported 260 shapes on a slide
    // that held 24.
    slideId: it.target.slideId,
    // What this redraw will have drawn, for the NEXT update to diff against.
    sceneTag: sceneFingerprint(it.scene),
    // The recorded frame origin, shifted by however far the user has dragged
    // the chart since it was tagged (livePos - anchor). Untouched, that delta
    // is zero and the chart re-renders exactly where it is; dragged, it
    // follows the drag. Measured against the LIVE shape (`at`), never the
    // caller's snapshot — the pane holds one EditTarget from when the chart
    // was loaded and reuses it for every update, so a snapshot-based delta
    // reports no movement and puts a dragged chart back. Charts with no
    // usable origin tag fall back to the shape's own position.
    left: frame.left,
    top: frame.top,
    altText: it.scene.desc,
    altTitle: it.scene.title,
  };
}
