/**
 * Updating charts, the redraw: draw the new chart, group it, and remove the old one.
 *
 * Holds the redraw's ledger and half-write bookkeeping, the abandon-and-judge path for a draw that fails, the removal of
 * the old chart, and the slide-churn tally the orphan instrument reads. Split out of `update-chart.ts`.
 */
import { estimateOfficeShapes, type Scene } from "../core/scene";
import { trace } from "../core/trace";
import { loadedValue } from "./office-proxy-read";
import { errorText } from "./office-error-text";
import { sceneFingerprint } from "../core/scene-diff";
import type { EditTarget, InsertOptions, SlideThunk } from "./render-types";
import {
  forgetShapesDrawnOn,
  replacedShapeCount,
  markMayNotMatch,
  markUntouched,
  mayNotMatchOf,
  type MayNotMatchInfo,
  untouchedOf,
} from "./run-state";
import { boundedSync, isTimeout } from "./host-deadline";
import { forgetNamedShape } from "./named-shape";
import { step } from "./host-run";
import { type Frame } from "./frame-origin";
import { groupAndTagAll, type Grouping } from "./group-tag";
import { throwIfStopped } from "./run-stop";
import { settleHalfWrite, type Reread, type Settled } from "./half-write";
import type { SeenOnTheSlide, WriteStarted } from "./shape-evidence";
import { chartShapesOf, keepResizedSize } from "./in-place";
import { keepPartsListedAll, readDrawNonces, shapesKeptOnTheSlide } from "./parts-list-kept";
import { CHART_DRAW_TAG, CHART_ORIGIN_TAG, CHART_SCENE_TAG } from "./chart-tags";
import { identifyDrawDebris, pictureLeftover } from "./draw-debris";
import { needsPreGroupRefresh, renderShapesChunked } from "./render-shapes";
import { notePictureRefused, takePictureRefused } from "./run-state";
import { freshSlideFacts, readUntilGone, readUntilNotMissing, slideFactsHere, type SlideFacts } from "./draw-first";
import { type ChartBox, drawnChartBox, settleUntaggedCharts } from "./settle";
import { ZOrderPlan } from "./z-order";
import {
  type ResolvedChart,
  type UpdateItem,
  confirmedAt,
  confirmedParts,
  resolveChartsToUpdate,
} from "./update-resolve";
import { sweepShapesById } from "./shape-sweep";
import { proveNewCharts, type NewChart, type NewChartState } from "./new-chart-proof";
import { supports } from "./host-support";

/** What one slide's redraws replaced and drew, for the orphan instrument. See `reportOrphanedShapes`. */
export type SlideChurn = { removed: number; drew: number; charts: number; withParts: number; atRisk: number };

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
export interface RedrawChart {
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
export interface RedrawLedger {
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
  /** Charts handed a picture that were drawn as shapes: the host refused it, or takes none. */
  pictureRefused: Set<number>;
  /** Chart index to the ids of a first attempt its repair replaced, which the host may still show late: watched at the very end. */
  lateWatch: Map<number, { slideId: string; ids: string[] }>;
  /** The failures of charts the new-chart proof refused, in order: a batch where nothing else stands throws the first. */
  failed: unknown[];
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
export async function settleStoppedWrite(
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
    // The draw says whether it fell back from a picture on the run's one flag: read here, after each chart's own draw, so the answer is per chart.
    notePictureRefused(false);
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
      // The attempt that stands decides whether the picture was refused.
      notePictureRefused(false);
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
    if (takePictureRefused()) ledger.pictureRefused.add(i);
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
export async function redrawChart(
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
  /** The id of the new chart's own group, when it is on the slide: the group is cleared by that id, and its members go with it. */
  groupId?: string,
): Promise<unknown> {
  let mayRemain: number;
  let stayed = 0;
  try {
    const found = await identifyDrawDebris(slideId, before, drawn, isTimeout(err), groupId ? [groupId] : []);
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
  if (final.verdict === "old") return failure;
  // The new scene: a caller that can count the chart as updated drops this failure; from any other it is not "untouched".
  const state = final.verdict === "new" ? "unreadable" : final.verdict;
  return markMayNotMatch(failure, { slideId, state, mayRemain: untouchedOf(failure)?.mayRemain ?? 0 });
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

/** The new chart could not be shown on the slide as a group with its settings: the old chart stays and the new one's shapes are cleared. */
class NewChartNotThere extends Error {
  constructor(what: "group" | "config") {
    super(
      what === "group"
        ? "PowerPoint did not keep the new chart's group"
        : "PowerPoint did not keep the new chart's settings",
    );
  }
}

type Grouped = Awaited<ReturnType<typeof groupAndTagAll>>;

/**
 * Whether the config is expected on the new chart: the draw tags it, and the grouping said the write landed (or could not say). A write
 * the host REFUSED is not claimed: that chart is the settle's to tag after the run and the pane says "no config" over it.
 */
function configIsClaimed(t: Grouped[number] | undefined, tags: boolean): boolean {
  return tags && supports("1.3") && !!(t?.tagged || t?.tagUnconfirmed);
}

/**
 * A failure that cleared several charts' shapes says what ALL of them left: `abandonDraw` marks the one error per chart, and the
 * last mark would stand alone. Sums what each chart's clearing reported. One chart in doubt (`doubt`) puts the failure in doubt.
 */
function sumUntouched(
  failure: unknown,
  parts: { mayRemain: number; stayed: number }[],
  slideId: string,
  doubt: MayNotMatchInfo | undefined,
): unknown {
  const mayRemain = parts.reduce((n, p) => n + p.mayRemain, 0);
  if (doubt) return markMayNotMatch(failure, { ...doubt, mayRemain });
  if (parts.length < 2) return failure;
  const stayed = parts.reduce((n, p) => n + p.stayed, 0);
  const info = { slideId, mayRemain, ...(stayed > 0 ? { stayed } : {}) };
  return untouchedOf(failure) ? markUntouched(failure, info) : failure;
}

/**
 * Clear every chart this batch drew beside its old one, for a failure of the grouping and tagging or a Stop while the new charts were
 * checked: each old chart is untouched. `groups` names the groups already made, which are cleared by their own id.
 */
async function abandonAll(
  err: unknown,
  ledger: RedrawLedger,
  redraws: Map<number, RedrawChart>,
  groups: Map<number, string>,
): Promise<unknown> {
  let failure: unknown = err;
  const parts: { mayRemain: number; stayed: number }[] = [];
  let slideId = "";
  let doubt: MayNotMatchInfo | undefined;
  for (const [i, first] of ledger.drawnFirst) {
    slideId = redraws.get(i)!.it.target.slideId;
    failure = await abandonDraw(err, slideId, first.before?.ids, first.drawn, ledger.halves.get(i), groups.get(i));
    doubt ??= mayNotMatchOf(failure);
    const u = untouchedOf(failure) ?? mayNotMatchOf(failure);
    parts.push({ mayRemain: u?.mayRemain ?? 0, stayed: (u && "stayed" in u ? u.stayed : 0) ?? 0 });
  }
  return sumUntouched(failure, parts, slideId, doubt);
}

/**
 * THE LAST LOOK BEFORE THE OLD CHARTS GO (`new-chart-proof.ts`): a fresh context reads each new chart off its slide, and a chart it
 * CONTRADICTS (own shapes loose and no group, or no config on the group) is not allowed to cost its old chart. A missing config is
 * written once more by the settle; what is still contradicted keeps its old chart and has its new shapes cleared, as a draw that failed
 * does. Charts nothing is known of (no answer, a refusal, a short listing) go on. Answers the charts that failed; a Stop throws.
 */
async function proveBeforeDelete(
  ledger: RedrawLedger,
  redraws: Map<number, RedrawChart>,
  tagged: Grouped,
  groups: Map<number, string>,
  route: Pick<RedrawRoute, "onFailed">,
): Promise<unknown[]> {
  const asked: { i: number; chart: NewChart }[] = [];
  const made = new Map<number, string>();
  for (const [i, first] of ledger.drawnFirst) {
    const ri = ledger.placed.get(i);
    const shapeId = ri === undefined ? undefined : tagged[ri]?.target?.id;
    if (!shapeId) continue;
    const { it, opts } = redraws.get(i)!;
    const drawnIds = first.drawn.flatMap((sh) => idOf(sh) ?? []);
    asked.push({
      i,
      chart: {
        slideId: it.target.slideId,
        shapeId,
        drawnIds,
        wantConfig: configIsClaimed(tagged[ri!], !!opts.tagData),
      },
    });
    // A group the draw did not make loose is a new shape of its own: cleared by its id when the chart is not allowed to stay.
    if (!drawnIds.includes(shapeId)) {
      groups.set(i, shapeId);
      made.set(i, shapeId);
    }
  }
  // Held from the answer until a WHOLE listing of the slide does not show it: a group that never landed is nothing to clear or count.
  const indexOf = new Map(asked.map((a) => [a.chart, a.i]));
  const states = await proveNewCharts(
    asked.map((a) => a.chart),
    true,
    (chart, seen) => {
      const i = indexOf.get(chart)!;
      if (seen === "absent") groups.delete(i);
      else if (made.has(i)) groups.set(i, made.get(i)!);
    },
  );
  const bare = asked.filter((_, k) => states[k] === "bare");
  if (bare.length) await settleBare(bare, states, asked, redraws, tagged, ledger);
  const failures: unknown[] = [];
  for (const [k, { i, chart }] of asked.entries()) {
    if (states[k] !== "loose" && states[k] !== "bare") continue;
    const first = ledger.drawnFirst.get(i)!;
    const { it } = redraws.get(i)!;
    const err = new NewChartNotThere(states[k] === "loose" ? "group" : "config");
    trace("draw", "the redrawn chart is not on the slide as a group with its settings — keeping the old chart", {
      chart: i,
      state: states[k],
    });
    // A group that IS on the slide, bare, is cleared by its id (its members go with it); loose shapes are cleared one by one.
    const bareGroup = states[k] === "bare" ? groups.get(i) : undefined;
    const failure = await abandonDraw(
      err,
      chart.slideId,
      first.before?.ids,
      bareGroup ? [] : first.drawn,
      ledger.halves.get(i),
      bareGroup,
    );
    ledger.drawnFirst.delete(i);
    ledger.placed.delete(i);
    route.onFailed?.(it, failure);
    failures.push(failure);
  }
  return failures;
}

/**
 * Write the config once more onto each new chart read as "bare", through the settle (`settle.ts`). A chart it lands is whole: the
 * grouping's answer is corrected (tagged, with the nonce the settle wrote). One the settle could not tell is read again.
 */
async function settleBare(
  bare: { i: number; chart: NewChart }[],
  states: NewChartState[],
  asked: { i: number; chart: NewChart }[],
  redraws: Map<number, RedrawChart>,
  tagged: Grouped,
  ledger: RedrawLedger,
): Promise<void> {
  const blind = new Set<string>();
  const nonces = new Map<string, string>();
  const settled = await settleUntaggedCharts(
    bare.map(({ i, chart }) => ({
      key: String(i),
      slideId: chart.slideId,
      tagData: redraws.get(i)!.opts.tagData!,
      shapeId: chart.shapeId,
    })),
    blind,
    nonces,
  );
  const unsure: typeof bare = [];
  const kept: Parameters<typeof keepRolledBackTags>[0] = [];
  for (const b of bare) {
    const k = asked.indexOf(b);
    const ri = ledger.placed.get(b.i)!;
    if (settled.has(String(b.i))) {
      const { tagUnconfirmed: _unconfirmed, nonce: first, ...rest } = tagged[ri];
      // The anchor holds the settle's nonce (none when its nonce write was not taken); `keepRolledBackTags` moves it to the first draw's.
      const own = nonces.get(String(b.i));
      tagged[ri] = { ...rest, tagged: true, ...(own ? { nonce: own } : {}) };
      states[k] = "there";
      kept.push({ answer: tagged[ri], chart: redraws.get(b.i)!, first });
    } else if (blind.has(String(b.i))) unsure.push(b);
  }
  await keepRolledBackTags(kept);
  if (!unsure.length) return;
  // One read: the contradiction was already believed after the patient reads, and only the settle's own write is in question.
  const again = await proveNewCharts(
    unsure.map((u) => u.chart),
    false,
  );
  unsure.forEach((u, n) => (states[asked.indexOf(u)] = again[n]));
}

/**
 * The settle wrote the config (and a nonce of its own) alone. The rest of what rode the refused sync is written by id once more, as the
 * post-run settle does (`keepSettledPartsListed`), for every chart in ONE sync: an ungrouped chart's parts list, and the origin and scene
 * tags the grouping never reached. A list the host refuses again is said on the answer (`partsUnlisted`), because the next Update would
 * delete the anchor alone.
 *
 * THE ANSWER NAMES THE NONCE THE ANCHOR HOLDS, or the next Update finds no chart. Only an ungrouped chart's parts carry an owner tag (the
 * first draw's nonce, and a part is deleted only on a match), so only its by-id write moves the anchor from the settle's nonce to that one;
 * a grouped chart keeps the settle's. The first nonce is answered once the write is known to have landed, the settle's when it was
 * refused. A write nobody answered is read back once for all such charts; a read that fails too is answered with the settle's, the only
 * nonce known to be there (a wrong guess finds no chart and says so, it never takes another chart's shapes), and still said "may".
 */
async function keepRolledBackTags(
  charts: { answer: Grouped[number]; chart: RedrawChart; first: string | undefined }[],
): Promise<void> {
  const todo = charts.filter((c) => c.answer.target);
  if (!todo.length) return;
  const moves = todo.map((c) => !!c.answer.partIds?.length && !!c.first);
  const kept = await keepPartsListedAll(
    todo.map(({ answer, chart, first }, n) => {
      const target = answer.target!;
      const { left, top, sceneTag } = chart.opts;
      return {
        target: {
          slideId: chart.it.target.slideId,
          shapeId: target.id,
          left: target.left,
          top: target.top,
          partIds: answer.partIds,
        },
        also: [
          [CHART_ORIGIN_TAG, JSON.stringify([left ?? 60, top ?? 90, target.left, target.top])],
          ...(sceneTag ? [[CHART_SCENE_TAG, sceneTag] as [string, string]] : []),
          ...(moves[n] ? [[CHART_DRAW_TAG, first!] as [string, string]] : []),
        ],
      };
    }),
  );
  const silent = todo.map((_, n) => moves[n] && !!kept[n].partsUnlistedUnknown);
  const seen = await readDrawNonces(
    todo.flatMap((c, n) => (silent[n] ? [{ slideId: c.chart.it.target.slideId, shapeId: c.answer.target!.id }] : [])),
  );
  let next = 0;
  todo.forEach(({ answer, first }, n) => {
    const read = silent[n] ? seen[next++] : undefined;
    if (moves[n]) {
      if (silent[n]) {
        if (typeof read === "string") answer.nonce = read;
        else if (read === null) delete answer.nonce;
      } else if (!kept[n].partsUnlisted) answer.nonce = first;
    }
    // A read that shows the first nonce shows the whole write landed, the list with it.
    if (kept[n].partsUnlisted) answer.partsUnlisted = true;
    if (kept[n].partsUnlistedUnknown && !(silent[n] && read === first)) answer.partsUnlistedUnknown = true;
  });
}

/**
 * Steps 4-6 of an update, once every chart is drawn BESIDE its old one: group and tag the new charts (one sync each, however many),
 * prove each is on the slide, and only then take the old ones away. A refusal while grouping clears the new shapes and leaves every
 * old chart as it was; so does a chart the slide contradicts (`proveBeforeDelete`), alone, while the others go on.
 */
export async function groupThenRemoveOld(
  context: PowerPoint.RequestContext,
  ledger: RedrawLedger,
  redraws: Map<number, RedrawChart>,
  route: Pick<RedrawRoute, "onFailed">,
): Promise<Grouped> {
  const { rendered } = ledger;
  // 4-5. Group, then tag — one sync each, however many charts. The OLD charts are all still on the slide: a refusal here
  //    clears the new shapes and leaves them as they were.
  let tagged: Grouped;
  const groups = new Map<number, string>();
  try {
    tagged = await step("grouping and tagging the redrawn charts", () =>
      groupAndTagAll(
        context,
        // An update redraws every shape, so the same multi-batch staleness that
        // costs a fresh insert its group costs an edit its group too.
        rendered.map((r) => ({ ...r, refreshShapes: r.refreshShapes || needsPreGroupRefresh(r.created, r.opts) })),
      ),
    );
    // 5b. ANSWERED IS NOT LANDED: read the new charts off the slide before any old chart is deleted.
    ledger.failed = await proveBeforeDelete(ledger, redraws, tagged, groups, route);
  } catch (err) {
    throw await abandonAll(err, ledger, redraws, groups);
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
 * The options one chart's redraw is drawn with: the caller's own, and the four
 * things only the batch knows. One reader for the first attempt and for the
 * redraw that keeps a resized chart's size, which has a different scene to
 * fingerprint and the same frame to land on.
 */
export function redrawOptions(
  it: { scene: Scene; target: EditTarget; opts?: InsertOptions },
  frame: Frame,
): InsertOptions {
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
