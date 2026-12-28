/**
 * Reading the shapes on a slide by name and geometry.
 */
import { isLive, loadedItems, loadedValue } from "./office-proxy-read";
import { trace } from "../core/trace";
import { ppRun } from "./host-run";
import { boundedRun, boundedSync } from "./host-deadline";
import { BATCH_TIMEOUT_MS, READBACK_TIMEOUT_MS } from "./host-timing";
import { supports } from "./host-support";
import { shapesDrawnOn } from "./run-state";
import { isStopRequested, untilStopped } from "./run-stop";
import { CHART_DRAW_TAG, drawNonceOf, GROUP_NAME } from "./chart-tags";

/**
 * A named shape's geometry AS THE HOST HOLDS IT, rotation included.
 *
 * Answers one question: when this host is handed a rotated shape, does `left`/`top` mean the box BEFORE rotation, which is what
 * this renderer assumes (`addSegment` places a rotated rectangle of the segment's LENGTH at the midpoint; `arrowheadBox` offsets
 * its box the same way), or the bounding box after it?
 *
 * `rotation` is itself PowerPointApi 1.10, so it is loaded in its own try: a host that lacks it must still answer the geometry.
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
      await boundedSync(context, "reading the slide's shapes", READBACK_TIMEOUT_MS);
      if (!isLive(slide)) return null;
      // `items/type` alongside the geometry, because the shapes worth measuring are usually inside groups (see the descent below).
      slide.shapes.load("items/name,items/left,items/top,items/width,items/height,items/type");
      // Asked of the API set, not tried: `load` only queues, so a host below 1.10 rejects the sync and all the geometry with it.
      const rotated = supports("1.10");
      if (rotated) slide.shapes.load("items/rotation");
      await boundedSync(context, "reading the slide's shapes", READBACK_TIMEOUT_MS);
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
       * NOTHING ON THE SLIDE MATCHED, WHICH IS THE NORMAL CASE FOR A CHART: a drawn chart is normally grouped, so the slide
       * lists only the group, called `PowerChart`, and none of the parts. The parts are read through the groups.
       *
       * ONLY ON SHAPES THE HOST CALLS A GROUP. Measured: `Shape.group` on anything else returns GeneralException and POISONS THE SYNC
       * it was queued in. Case-folded because `PowerPoint.ShapeType` spells it `group`.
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
          if (rotated) members.load("items/rotation");
          collections.push(members);
        } catch {
          // One group refusing is not the others refusing.
        }
      }
      await boundedSync(context, "reading the slide's shapes", READBACK_TIMEOUT_MS);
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
 * `withLoneDraw` also reads the draw tag of the slide's one shape when it is named `PowerChart` (the swap gate asks it to tell the
 * target from another chart that took its id): one value read of one shape, so the transfer is bounded by one tag. `"key"` asks only
 * whether the tag is there (`noDraw`), for a target that remembers no nonce: nothing is transferred. `onlyIfId` reads the tag only
 * when the lone shape's id (from this same listing) equals it: a lone chart under another id is not the target whatever its tag
 * holds, and a co-author's chart with a huge draw value must not cost a value transfer. No extra sync.
 *
 * Two answers, kept apart on purpose: "the slide holds these shapes" and "the host did not answer for this slide's shapes". Measured,
 * PowerPoint on the web refuses the shape collection while the slide itself answers fine, and a caller that collapsed them into a
 * list would read a refusal as an empty slide.
 *
 * `null` covers all of it: the slide would not resolve, the collection did not load, or the list could not be corroborated against
 * the slide's own count. That last one catches a collection answering SHORT without throwing (measured on a stalled host), which
 * by name alone looks like a slide that really is that bare. `getCount` is a scalar rather than a load, so it does not count
 * against the >50-item load ceiling (office-js#4272); it can throw outright on a host that does not offer it, which costs the
 * corroboration and nothing else.
 */
export async function slideShapeList(
  slideId: string,
  withLoneDraw: boolean | "key" = false,
  onlyIfId?: string,
  budgetMs?: number,
): Promise<ListedShape[] | null> {
  try {
    const read = (context: PowerPoint.RequestContext) => listSlide(context, slideId, withLoneDraw, onlyIfId);
    // QUIET: the caller answers a late or missing listing itself (a no at the swap gate, a fallback), so a late answer is recorded
    // but never shown as a red note about a read whose fallback already worked.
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
  await boundedSync(context, "listing the slide's shapes", READBACK_TIMEOUT_MS);
  if (!isLive(slide)) return null;
  slide.shapes.load("items/id,items/name");
  let count: { value: number } | undefined;
  try {
    count = slide.shapes.getCount();
  } catch {
    count = undefined;
  }
  await boundedSync(context, "listing the slide's shapes", READBACK_TIMEOUT_MS);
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
 * True when the slide holds ONE shape and that shape is the target's own SSF Charts group, i.e. replacing the whole slide loses
 * nothing but the chart itself.
 *
 * The gate on `replaceSlideWithDeck`. A swap is the fastest update, but the new slide is a NEW slide: speaker notes, transitions
 * and anything else the old one carried do not come with it, so it is only offered where there is demonstrably nothing else to lose.
 *
 * An unreadable slide answers NO. The gate authorises DELETING the user's slide, it is consulted after the host has stalled (when
 * the shape collection stops answering), and a wrong yes cannot be undone but by Ctrl-Z.
 *
 * An EMPTY slide counts, but only on a slide THIS RUN has not drawn on: a bare slide has nothing to lose, and a failed redraw that
 * deleted the chart group and swept its litter leaves exactly that. But a hollow read (the collection and `getCount()` BOTH
 * answering zero for a slide that holds a `PowerChart`; measured) is byte-for-byte an empty slide, and no amount of reading tells
 * them apart. `shapesDrawnOn` is the one signal outside the collection: this host does not list the shapes A RUN JUST ADDED, so a
 * zero on a slide this run has added shapes to is the refusal, not an empty slide. It costs no host call. The count is NET:
 * `deleteShapesById` gives back what it sweeps, so a run that took all its shapes off again reads zero and its empty read is
 * believed, while shapes still sitting there unlisted read non-zero and are refused.
 *
 * A LONE `PowerChart` IS THE CHART BEING UPDATED ONLY IF IT IS THE TARGET'S OWN SHAPE: with charts A and B on a slide and A deleted
 * by a co-author, swapping would replace B with A. The lone shape must carry the target's shape id and, where the target has one,
 * its draw nonce (a chart that took A's freed id has another). A target with NO nonce (an older build's chart) is the lone shape
 * only if that holds no draw tag either, asked by key (a chart this build draws always has one: `anchor-proof.ts`). No target
 * proven, no swap.
 */
export async function slideHoldsOnlyChart(slideId: string, target: SwapTarget): Promise<boolean> {
  // THE DEADLINE IS THE BATCH BUDGET, NOT THE SELECTION ONE. This lists every shape of a slide in several syncs, and
  // `SELECTION_TIMEOUT_MS` (4s) is sized for reads of one shape's bounds. Measured, an idle host stalls a flat 4,000ms on its first
  // read after sitting, so a gate that gave up at 4s would say no to a fine slide. A late answer is a no, never a yes.
  // A STOP ENDS THE WAIT, AND IS A NO: the listing is bounded only by the batch budget, and a pressed Stop is never a yes to
  // deleting a slide.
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
 * would not answer. Asked of the lone shape only and only where the target remembers a nonce; a tag value has no length-first
 * form, so the one read is accepted.
 */
async function loneDrawOf(
  context: PowerPoint.RequestContext,
  shape: PowerPoint.Shape,
): Promise<string | null | undefined> {
  try {
    const draw = shape.tags.getItemOrNullObject(CHART_DRAW_TAG);
    draw.load("value");
    await boundedSync(context, "looking for the chart", READBACK_TIMEOUT_MS);
    return drawNonceOf(draw);
  } catch {
    return undefined;
  }
}

/** Whether the lone shape holds NO draw tag, asked by key alone: true when none, false when one, undefined if the host would not answer. */
async function loneNoDrawOf(context: PowerPoint.RequestContext, shape: PowerPoint.Shape): Promise<boolean | undefined> {
  try {
    const draw = shape.tags.getItemOrNullObject(CHART_DRAW_TAG);
    draw.load("key");
    await boundedSync(context, "looking for the chart", READBACK_TIMEOUT_MS);
    return loadedValue(() => draw.isNullObject);
  } catch {
    return undefined;
  }
}
