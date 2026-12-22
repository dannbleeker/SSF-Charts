/**
 * Reading the shapes on a slide by name and geometry.
 */
import { isLive, loadedItems, loadedValue } from "./office-proxy-read";
import { trace } from "../core/trace";
import { ppRun } from "./host-run";
import { boundedRun } from "./host-deadline";
import { BATCH_TIMEOUT_MS } from "./host-timing";
import { supports } from "./host-support";
import { shapesDrawnOn, slidesWithALostChart } from "./run-state";
import { isStopRequested, untilStopped } from "./run-stop";
import { CHART_DRAW_TAG, drawNonceOf, GROUP_NAME } from "./chart-tags";

/**
 * The names of every shape on a slide, or `null` when the host would not say.
 *
 * Two answers, kept apart on purpose. "The slide holds these shapes" and "the
 * host did not answer for this slide's shapes" are different facts, and this
 * host produces the second constantly — the shape collection is the one thing
 * PowerPoint on the web reliably refuses (`the re-read before grouping came
 * back empty drew=24`), while the slide itself answers fine. A caller that
 * collapses them into a list reads a refusal as an empty slide.
 *
 * `null` covers all of it: the slide would not resolve, the collection did not
 * load, or the list could not be corroborated against the slide's own count.
 * That last one is what catches a collection answering SHORT without throwing
 * — observed on a stalled host as `shapesExpected=19 shapesSeen=15`, and
 * indistinguishable by name alone from a slide that really is that bare.
 * `getCount` is a scalar rather than a load, so it does not count against the
 * >50-item load ceiling (office-js#4272); it can throw outright on a host that
 * does not offer it, which costs the corroboration and nothing else.
 */
/**
 * A named shape's geometry AS THE HOST HOLDS IT, rotation included.
 *
 * Written for one question nobody could answer after 333 rounds: when this host
 * is handed a rotated shape, does `left`/`top` mean the box BEFORE rotation —
 * which is what this renderer assumes everywhere — or the bounding box after it?
 *
 * It matters far past a diagnostic. `addSegment` draws a solid diagonal as a
 * rectangle of the segment's LENGTH, placed at the midpoint and then rotated;
 * `arrowheadBox` offsets its box on the same assumption. If the host means the
 * rotated box, every diagonal in every line, scatter, radar and violin chart is
 * placed wrong — and no round could ever have seen it, because the harness draws
 * only `clustered`, whose one line node is the horizontal baseline.
 *
 * `rotation` is itself PowerPointApi 1.10, so it is loaded in its own try: a
 * host that lacks it must still answer the geometry rather than failing the
 * whole read.
 */
export async function shapeGeometryByName(
  slideId: string,
  match: (name: string) => boolean,
): Promise<
  { name: string; left: number; top: number; width: number; height: number; rotation: number | null }[] | null
> {
  try {
    return await ppRun(async (context) => {
      const slide = context.presentation.slides.getItemOrNullObject(slideId);
      slide.load("id");
      await context.sync();
      if (!isLive(slide)) return null;
      // `items/type` alongside the geometry, because the shapes worth measuring
      // are usually not on the slide — see the descent below.
      slide.shapes.load("items/name,items/left,items/top,items/width,items/height,items/type");
      // Separate load, separate failure: on a host below 1.10 asking for
      // `rotation` can reject the sync it rides in, and the geometry is the
      // half worth having either way.
      let rotated = true;
      try {
        slide.shapes.load("items/rotation");
      } catch {
        rotated = false;
      }
      await context.sync();
      const items = loadedItems(slide.shapes);
      if (!items) return null;
      const read = (s: PowerPoint.Shape) => ({
        name: String(loadedValue(() => (s as unknown as { name: string }).name) ?? ""),
        left: Number(loadedValue(() => s.left)),
        top: Number(loadedValue(() => s.top)),
        width: Number(loadedValue(() => s.width)),
        height: Number(loadedValue(() => s.height)),
        rotation: rotated ? (loadedValue(() => (s as unknown as { rotation: number }).rotation) ?? null) : null,
      });
      const keep = (g: { name: string; left: number; top: number; width: number; height: number }) =>
        match(g.name) && [g.left, g.top, g.width, g.height].every((n) => Number.isFinite(n));
      const top = items.map(read).filter(keep);
      if (top.length) return top;

      /**
       * NOTHING ON THE SLIDE MATCHED, WHICH IS THE NORMAL CASE FOR A CHART.
       *
       * `insertSceneIntoSlide` groups what it draws, so a slide holding six
       * charts lists six shapes, all called `PowerChart`, and not one of the
       * parts. Round 334 and 335 both skipped `where a rotated shape lands` on
       * exactly this — "the host would not report the line segments' geometry"
       * — when the host had reported everything it was asked for and the
       * segments were simply never in the collection.
       *
       * ONLY ON SHAPES THE HOST CALLS A GROUP. `Shape.group` on anything else
       * returns GeneralException and POISONS THE SYNC it was queued in;
       * `queueGroupMembers` carries the archive's count of that — 76 times
       * across 38 rounds. Case-folded because `PowerPoint.ShapeType` spells it
       * `group`, the same fold `contentShapes` needs.
       */
      if (!supports("1.8")) return [];
      const groups = items.filter(
        (s) => String(loadedValue(() => (s as unknown as { type?: string }).type) ?? "").toLowerCase() === "group",
      );
      if (!groups.length) return [];
      const collections: PowerPoint.ShapeScopedCollection[] = [];
      for (const g of groups) {
        try {
          const members = (g as unknown as { group?: { shapes?: PowerPoint.ShapeScopedCollection } }).group?.shapes;
          if (!members) continue;
          members.load("items/name,items/left,items/top,items/width,items/height");
          if (rotated) {
            try {
              members.load("items/rotation");
            } catch {
              /* the geometry is still worth having — see above */
            }
          }
          collections.push(members);
        } catch {
          // One group refusing is not the others refusing, and it must not cost
          // the whole reading.
        }
      }
      // No early return on an empty `collections`: the loop below produces an
      // empty reading from it anyway, and the sync costs nothing when nothing
      // was queued. A guard that only restates what the code already does is a
      // branch to keep honest for no gain.
      await context.sync();
      const inner: ReturnType<typeof read>[] = [];
      for (const c of collections) {
        const members = loadedItems(c as unknown as PowerPoint.ShapeCollection);
        if (!members) continue;
        for (const m of members) {
          const g = read(m);
          if (keep(g)) inner.push(g);
        }
      }
      return inner;
    });
  } catch {
    return null;
  }
}

/** One shape of a slide's listing. `draw` is asked only of a lone shape named `PowerChart`: its draw tag, null if it has none. */
export interface ListedShape {
  id: string;
  name: string;
  draw?: string | null;
  /** The lone shape's draw tag by KEY (`withLoneDraw: "key"`): true when it holds none, false when it holds one, absent when unanswered. */
  noDraw?: boolean;
}

/**
 * The slide's shapes, id and name, read through the collection (never by id: the web host refuses a by-id lookup).
 * `withLoneDraw` also reads the draw tag of the slide's one shape when it is named `PowerChart` (the swap gate asks it
 * to tell the target from another chart that took its id): one value read of one shape, taken from the collection's own
 * item, so a slide of many shapes is never asked and the transfer is bounded by one tag, per gate. `"key"` asks only
 * whether the tag is there (`noDraw`), for a target that remembers no nonce: nothing is transferred. `onlyIfId` reads the
 * tag only when the lone shape's id (from this same listing) equals it: the swap gate passes the target's id, because a
 * lone chart under another id is not the target whatever its tag holds, and a co-author's chart with a huge draw value
 * must not cost a value transfer (times three per refused swap: the gate and its two rechecks). No extra sync.
 */
export async function slideShapeList(
  slideId: string,
  withLoneDraw: boolean | "key" = false,
  onlyIfId?: string,
  budgetMs?: number,
): Promise<ListedShape[] | null> {
  try {
    const read = (context: PowerPoint.RequestContext) => listSlide(context, slideId, withLoneDraw, onlyIfId);
    // QUIET: the caller answers a late or missing listing itself (a no at the swap gate, a fallback), so the host
    // answering after the deadline is recorded (`deadlinesFired`, `lastLateSync`) and never shown as a red note about
    // a read whose fallback already worked. See `withTimeout`'s `quiet`.
    return await (budgetMs === undefined ? ppRun(read) : boundedRun("listing a slide's shapes", read, budgetMs, true));
  } catch {
    return null;
  }
}

async function listSlide(
  context: PowerPoint.RequestContext,
  slideId: string,
  withLoneDraw: boolean | "key",
  onlyIfId: string | undefined,
): Promise<ListedShape[] | null> {
  const slide = context.presentation.slides.getItemOrNullObject(slideId);
  slide.load("id");
  await context.sync();
  if (!isLive(slide)) return null;
  slide.shapes.load("items/id,items/name");
  let count: { value: number } | undefined;
  try {
    count = slide.shapes.getCount();
  } catch {
    count = undefined;
  }
  await context.sync();
  const items = loadedItems(slide.shapes);
  if (!items) return null;
  const read = items.map((s) => ({
    id: loadedValue(() => (s as unknown as { id: string }).id),
    name: loadedValue(() => (s as unknown as { name: string }).name),
  }));
  const n = count ? loadedValue(() => count.value) : undefined;
  if (typeof n !== "number" || n !== read.length) {
    trace("insert", "the host would not corroborate a slide's shapes", { slideId, seen: read.length, count: n });
    return null;
  }
  const listed: ListedShape[] = read.map((s) => ({
    id: typeof s.id === "string" ? s.id : "",
    name: typeof s.name === "string" ? s.name : "",
  }));
  if (
    withLoneDraw &&
    listed.length === 1 &&
    listed[0].name === GROUP_NAME &&
    (onlyIfId === undefined || listed[0].id === onlyIfId)
  ) {
    if (withLoneDraw === "key") listed[0].noDraw = await loneNoDrawOf(context, items[0]);
    else listed[0].draw = await loneDrawOf(context, items[0]);
  }
  return listed;
}

/** The names alone, for callers that do not need to tell one shape from another. */
export async function slideShapeNames(slideId: string): Promise<string[] | null> {
  return (await slideShapeList(slideId))?.map((s) => s.name) ?? null;
}

/**
 * True when the slide holds ONE shape and that shape is an SSF Charts group —
 * i.e. replacing the whole slide loses nothing but the chart itself.
 *
 * The gate on `replaceSlideWithDeck`. A slide swap is the fastest possible
 * update (one host call instead of a redraw), but the new slide is a NEW
 * slide: speaker notes, transitions and anything else the old one carried do
 * not come with it. So it is only ever offered where there is demonstrably
 * nothing else to lose.
 *
 * An unreadable slide answers NO. This gate authorises DELETING the user's
 * slide — their logo, their title, their footnote, replaced by a generated one
 * that carries none of it and no speaker notes either — and it is consulted
 * only AFTER the host has already stalled, which is exactly when the shape
 * collection stops answering. It is the one gate in the file where being wrong
 * cannot be undone by anything but Ctrl-Z, so "I could not check" is not a
 * licence.
 *
 * An EMPTY slide counts — but only on a slide THIS RUN has not drawn on. The
 * question is "would replacing this slide lose anything the user put here", and
 * for a bare slide the answer is no; the gate used to insist on seeing exactly
 * one chart group, so the moment a failed redraw had deleted that group (and
 * its litter had been swept) the swap disqualified itself on the evidence of
 * its own damage, which left the one case this fallback exists for as the one
 * case it refused.
 *
 * The qualification is round `957aca0`, which broke the premise the empty case
 * rested on. `slideShapeNames` corroborates the collection against
 * `getCount()`, and that is what catches a hollow read — but on that round BOTH
 * answered zero for a slide holding a shape named `PowerChart`, so an empty
 * answer and an empty slide were byte-for-byte the same answer. The fake can
 * now produce it (`faults.slideReadsEmptyAfterPicture`) and no amount of
 * reading tells them apart.
 *
 * `shapesDrawnOn` is the one signal outside the collection, and it separates
 * them along the pathology's own documented line: this host does not list the
 * shapes A RUN JUST ADDED. So a zero on a slide this run has added shapes to is
 * not credible — it is the refusal, and believing it deletes the user's logo,
 * title and speaker notes for a slide that still holds them. A zero on a slide
 * this run never touched is credible, and that is exactly the case the empty
 * branch was added for: a chart whose delete landed and whose adds did not
 * leaves nothing drawn and nothing on the slide.
 *
 * Costs no host call — the count is bookkeeping this run already keeps.
 *
 * The count being NET is what keeps the fallback alive rather than merely
 * safe. `deleteShapesById` gives the slide's count back what it sweeps, and the
 * caller sweeps the stalled redraw's litter immediately before asking this
 * question — so a run that put shapes on the slide and took all of them off
 * again reads zero here and its empty read is believed, which is exactly the
 * "failed redraw, litter swept" case the empty branch was added for. A run
 * whose shapes are still sitting there unlisted reads non-zero and is refused.
 * Both halves come from the same subtraction.
 *
 * A LONE `PowerChart` IS THE CHART BEING UPDATED ONLY IF NONE WAS DESTROYED. The
 * single-group branch dates from before an update deleted its chart first, and
 * it never asked WHICH chart the one left was. It is asked after the failed
 * redraw's litter is swept, so on a slide that held charts A and B a failed
 * redraw of A leaves B alone — one group, or one picture, named `PowerChart` —
 * and the gate authorised replacing the slide with a generated one holding only
 * A. The user's note names notes, transitions and animation as the cost; a
 * second chart is not on the list. The slide cannot say which is which, so the
 * update's own record (`slidesWithALostChart`) decides: where a chart was
 * destroyed, whatever one is left is not it. The empty branch needs no such
 * record, because an empty slide has nothing else on it to lose.
 *
 * AND IT HAS TO BE THE TARGET'S OWN SHAPE, whether or not a chart was destroyed. A chart deleted by a co-author (not by
 * this update) leaves no record at all: with charts A and B on a slide and A gone, an update of A's stale target that
 * failed its first sync found one `PowerChart` and swapped the slide for one holding only A, destroying B and bringing
 * A back. The lone shape must carry the target's shape id and, where the target has one, its draw nonce (a chart that
 * took A's freed id has another). A target with NO nonce (an older build's chart) is the lone shape only if that holds no
 * draw tag either, asked by key (a chart this build draws always has one: `anchor-proof.ts`). No target proven, no swap.
 */
export async function slideHoldsOnlyChart(slideId: string, target: SwapTarget): Promise<boolean> {
  // THE DEADLINE IS THE BATCH BUDGET, NOT THE SELECTION ONE. This is a listing of every shape on a slide in three syncs
  // (load, count, a tag read), not one question about one shape, and `SELECTION_TIMEOUT_MS` (4s) is sized for the click-path
  // reads of a single shape's bounds. 4s is also what an idle host costs on a first call: `SLIDE_SIZE_TIMEOUT_MS` records
  // a 4,000ms flat stall on the first read after the host sat, of a call that then answers in 250-500ms. A gate that
  // gave up at 4s would say no to a slide that is fine and end a swap as "duplicated". The nearest existing reads of
  // the same thing, "listing the slide's shapes before/after drawing" (draw-debris.ts) and "counting a slide's shapes"
  // (deck-slides.ts), are bounded by `BATCH_TIMEOUT_MS` (the default of `boundedSync`), so this uses it: long enough for
  // a slow host, still finite, and a no (never a yes) when it passes. The recheck asks up to twice, so a wedged host
  // costs the swap at most twice this before both slides are kept.
  // A STOP ENDS THE WAIT, AND IS A NO. The listing is bounded only by the batch budget (45 s on a wedged host, and the
  // recheck asks up to twice), and nothing between the stall and the delete read the Stop flag. A pressed Stop is never
  // a yes to deleting a slide.
  if (isStopRequested()) return false;
  const list = await untilStopped(
    slideShapeList(slideId, target.nonce ? true : "key", target.shapeId, BATCH_TIMEOUT_MS),
    null,
  );
  if (!list || isStopRequested()) return false;
  const names = list.map((s) => s.name);
  if (names.length === 0) {
    const drew = shapesDrawnOn(slideId);
    if (drew > 0) {
      trace("insert", "not offering the slide swap: the slide read EMPTY after this run drew on it", {
        slideId,
        drew,
      });
      return false;
    }
    return true;
  }
  if (names.length !== 1 || names[0] !== GROUP_NAME) return false;
  if (slidesWithALostChart.has(slideId)) {
    trace("insert", "not offering the slide swap: the chart being updated was destroyed, so the one left is another", {
      slideId,
    });
    return false;
  }
  // A lone chart is the one being updated only if it IS the target: the other chart of a slide whose chart was deleted
  // is not, and the swap would replace it with the deleted one.
  // No nonce on the target: the lone chart must hold no draw tag either (see `bareAnchorVerdict` in `anchor-proof.ts`).
  const isTheTarget = target.nonce ? list[0].draw === target.nonce : list[0].noDraw === true;
  if (list[0].id !== target.shapeId || !isTheTarget) {
    trace("insert", "not offering the slide swap: the lone chart is not the chart being updated", { slideId });
    return false;
  }
  return true;
}

/** The chart an update was asked for, as far as the swap gate needs to know it: its anchor's id and draw nonce. */
export interface SwapTarget {
  shapeId: string;
  nonce?: string;
}

/**
 * The draw tag of a shape taken from a loaded collection (one sync): its value, null if it has none, undefined if the host
 * would not answer. Asked of the lone shape only and only where the target remembers a nonce, so it is never asked of a
 * target whose nonce the scan refused as too long; a tag value has no length-first form, so the one read is accepted.
 */
async function loneDrawOf(
  context: PowerPoint.RequestContext,
  shape: PowerPoint.Shape,
): Promise<string | null | undefined> {
  try {
    const draw = shape.tags.getItemOrNullObject(CHART_DRAW_TAG);
    draw.load("value");
    await context.sync();
    return drawNonceOf(draw);
  } catch {
    return undefined;
  }
}

/** Whether the lone shape holds NO draw tag, asked by key alone: true when it has none, false when it has one, undefined if the host would not answer. */
async function loneNoDrawOf(context: PowerPoint.RequestContext, shape: PowerPoint.Shape): Promise<boolean | undefined> {
  try {
    const draw = shape.tags.getItemOrNullObject(CHART_DRAW_TAG);
    draw.load("key");
    await context.sync();
    return loadedValue(() => draw.isNullObject);
  } catch {
    return undefined;
  }
}
