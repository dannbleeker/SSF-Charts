/**
 * Which shapes a failed draw left on the slide, found by what the slide held before it began.
 *
 * A draw reads each batch's ids back on that batch's own sync, and the sweep that takes a failed
 * draw back used those ids alone. A host that commits the shapes and then will not say their ids
 * (`InvalidParam passed to GetItem(id)`, code 5010, on `load("id")`) left the sweep with nothing to
 * name: the first committed batch stayed on the slide and nothing said so, and an Update, which had
 * already deleted the old chart, reported no strays for a slide that held ten.
 *
 * The slide's own listing is the answer the host does give (a collection read is the one thing it
 * honours), so the draw takes one listing of the slide's ids before it starts, and after a failure
 * the shapes the draw added are the ids that are now there and were not then. Only ever ids that
 * were absent before the first shape was queued: a shape that was on the slide already is never in
 * the answer, so a sweep by it cannot take something the user owned.
 *
 * A NEW ID IS NOT PROOF THE DRAW MADE IT. A co-author's shape added while the draw runs is new on the
 * slide too, and the old sweep took every new id when there were no more of them than the draw had
 * queued: a count, which proves nothing (and `drawn` counts what was QUEUED, not what committed). A
 * shape is deleted only on positive evidence that this draw made it: its id was read back on a batch's
 * own sync, or it carries an engine part name AND exactly the box of a part the draw queued (the draw
 * records each box it hands the host, `recordQueuedBoxes`, and counts the boxes of a batch only once that batch's
 * own sync RESOLVED, `markBatchResolved`; each box proves one shape). Any other new
 * shape is counted `unidentified` and left: "up to N shapes from the failed draw remain".
 */
import { trace } from "../core/trace";
import { noteListingWhole } from "./listing-whole";
import { isEngineName } from "./part-evidence";
import { boundedSync, isTimeout } from "./host-deadline";
import { ppRun } from "./host-run";
import { loadedItems, loadedValue } from "./office-proxy-read";
import type { SlideThunk } from "./render-types";

/** What a failed draw left behind: the ids to sweep, and the shapes that cannot be named. */
export interface DrawDebris {
  /** Shapes the draw added and that can be taken off by id. */
  ids: string[];
  /**
   * An UPPER BOUND on the shapes the draw may have committed that could be neither named nor ruled
   * out: the draw's own shapes that came back without an id, when the slide's listing is no help.
   */
  unidentified: number;
  /**
   * The slide's listing as it was read AFTER the failure (the one that sorted the new shapes from the old), when it answered:
   * every id on it, and whether the slide's shape count, read in the same sync, agrees it is the whole slide. What a listing
   * taken BEFORE the failure said is stale once the host has stopped answering; this one is fresh. Absent when the read did
   * not answer (a host that has stopped answering, or one that refused it).
   */
  fresh?: { ids: Set<string>; whole: boolean };
}

/** A shape's box as the draw handed it to the host. */
interface Box {
  left: number;
  top: number;
  width: number;
  height: number;
}

/** The box each queued shape was added at: what lets the slide's listing prove a shape is the draw's. */
const queuedBoxes = new WeakMap<object, Box>();

/**
 * The shapes of batches whose sync resolved. A batch whose sync the host refused, or that never answered, was
 * not committed (or cannot be said to have been), so its queued boxes are no evidence that a shape on the
 * slide is the draw's: a co-author's lookalike (an engine part name and exactly that box) would otherwise be swept.
 */
const resolvedShapes = new WeakSet<object>();

/**
 * The shapes of batches whose sync NEVER ANSWERED (a timeout). Not "committed" and not "refused": the host may have run the batch, and
 * a batch it did run is on the slide whatever it never said (live, 2026-12-23: a first batch of ten stalled, the ten landed, and the
 * sweep, which counted no box of an unanswered batch, found 10 new shapes, proved 0 and left them). Their boxes are evidence of a
 * weaker kind than a resolved batch's, and are used only by `proveByBox` with a check a resolved batch's need not pass: the listed
 * type must be what the adder makes. They never enter the accounting of what was `committed`: nothing says these were.
 */
const unansweredShapes = new WeakSet<object>();

/** What each queued shape was added with (`addTextBox` ...), for the type check an unanswered batch's boxes must pass. */
const queuedAdder = new WeakMap<object, string>();

/** Note that the sync carrying these queued shapes resolved: their boxes may now prove the draw's own shapes. */
function markBatchResolved(batch: PowerPoint.Shape[]): void {
  for (const shape of batch) resolvedShapes.add(shape);
}

/**
 * A batch's boxes count when its sync resolved, or was refused with the one answer that says the shapes
 * COMMITTED and cannot be named (`InvalidParam passed to GetItem(id)`, the case this module exists for).
 * Any other refusal (a rejected command) and a sync that never answers say nothing was created, and a
 * shape on the slide at that batch's box is a co-author's: no proof.
 */
export function noteRefusedBatch(batch: PowerPoint.Shape[], err: unknown): void {
  if (isUnnameableRefusal(err)) markBatchResolved(batch);
  else if (isTimeout(err)) for (const shape of batch) unansweredShapes.add(shape);
}

/**
 * Whether the host's OWN words are `InvalidParam passed to GetItem(id)`: its message, or its debugInfo's,
 * and starting there. NOT `errorText(err)`: that prints `debugInfo.fullStatements`, the echoed source of the
 * batch, which carries the chart's own text, so a category or title that quotes the sentence made any
 * rejected batch count as committed and a co-author's lookalike at that box was swept.
 */
function isUnnameableRefusal(err: unknown): boolean {
  const words = (v: unknown) => typeof v === "string" && /^\s*InvalidParam passed to GetItem/i.test(v);
  if (typeof err === "string") return words(err);
  const e = err as { message?: unknown; debugInfo?: { message?: unknown } | null } | null;
  return words(e?.message) || words(e?.debugInfo?.message);
}

/** Queue the id read of a batch's shapes; a host that refuses it has committed them (see `noteRefusedBatch`). */
export function loadIdsOf(batch: PowerPoint.Shape[]): void {
  try {
    for (const shape of batch) shape.load("id");
  } catch (err) {
    noteRefusedBatch(batch, err);
    throw err;
  }
}

/** `sync`, noting what it says about whether `batch` was committed (`markBatchResolved`, `noteRefusedBatch`). */
export async function settleBatch(sync: Promise<void>, batch: PowerPoint.Shape[]): Promise<void> {
  try {
    await sync;
  } catch (err) {
    noteRefusedBatch(batch, err);
    throw err;
  }
  markBatchResolved(batch);
}

/** How far a listed box may be from the queued one: the host stores EMU, 1/12700 pt, and the fake exactly. */
const BOX_TOLERANCE = 0.05;

const ADDERS = new Set(["addGeometricShape", "addTextBox", "addLine"]);

/**
 * `shapes`, with every shape it adds remembered by the box it was added at (the last argument of each
 * adder). Nothing else about the collection changes. A draw adds its shapes through this and a failed
 * draw's sweep reads the boxes back (`identifyDrawDebris`).
 */
export function recordQueuedBoxes(shapes: PowerPoint.ShapeCollection): PowerPoint.ShapeCollection {
  return new Proxy(shapes, {
    get(target, prop) {
      const value: unknown = Reflect.get(target, prop);
      if (typeof value !== "function") return value;
      if (typeof prop !== "string" || !ADDERS.has(prop))
        return (...args: unknown[]) => (value as (...a: unknown[]) => unknown).apply(target, args);
      return (...args: unknown[]) => {
        const shape = (value as (...a: unknown[]) => unknown).apply(target, args);
        const box = args[args.length - 1] as Partial<Box> | undefined;
        if (
          shape &&
          typeof shape === "object" &&
          box &&
          [box.left, box.top, box.width, box.height].every(Number.isFinite)
        )
          queuedBoxes.set(shape, box as Box);
        if (shape && typeof shape === "object") queuedAdder.set(shape, prop);
        return shape;
      };
    },
  });
}

/**
 * Ask for the slide's shape ids on the NEXT sync, without syncing. Returns the collection to read
 * them off once that sync has run, or `undefined` when the load could not even be queued.
 *
 * For a caller that already has a sync to ride (an Update's delete): a redraw's round-trips do not
 * scale with anything, and a listing of its own per chart would make them.
 */
export function queueSlideShapeIds(getSlide: SlideThunk): PowerPoint.ShapeCollection | undefined {
  try {
    const shapes = getSlide().shapes;
    shapes.load("items/id");
    return shapes;
  } catch {
    return undefined;
  }
}

/**
 * WHAT A REFUSED PICTURE LEFT ON THE SLIDE. The picture is one rectangle whose id is read in the sync that carries it; a host
 * that refuses that sync may still have created the rectangle, and the cleanup delete (its own sync) is not known to have taken
 * either. The slide's listing and shape count are queued in the cleanup's own sync (a path only a refused picture takes, so a
 * draw that works pays nothing), and kept here by the draw's `sink` for whoever owns the answer to read once the draw is done.
 */
export interface PictureCleanup {
  /** A rectangle was queued and its cleanup was tried: without this there is nothing to say about the slide. */
  attempted?: true;
  /** The sync that carried the cleanup delete never answered: whether the rectangle went is not known. */
  unanswered?: true;
  listing?: PowerPoint.ShapeCollection;
  count?: { value: number };
}
const pictureCleanups = new WeakMap<object, PictureCleanup>();

/** Remember a refused picture's cleanup against the draw's sink. */
export function notePictureCleanup(sink: object, cleanup: PictureCleanup): void {
  pictureCleanups.set(sink, cleanup);
}

/**
 * What the picture rectangle a host refused left on the slide, once the draw is done: a COUNT of the shapes its listing names
 * that a baseline (proven whole, taken before the rectangle) did not hold: a shape the listing names is there, whole listing or
 * not. `0` only when the listing is proven whole too (it answered, the count in the same sync answered, they agree);
 * `"unknown"` when it names none and cannot show it is the whole slide, since "nothing is left" needs that; `undefined` when no picture was refused.
 */
export function pictureLeftover(sink: object, baseline: Set<string> | undefined): number | "unknown" | undefined {
  const c = pictureCleanups.get(sink);
  if (!c) return undefined;
  if (c.unanswered || !baseline) return "unknown";
  const items = c.listing ? loadedItems(c.listing) : undefined;
  if (!items) return "unknown";
  const total = shapeCountOf(c.count);
  const ids = items.map((s) => loadedValue(() => s.id));
  const readable = ids.filter((id): id is string => typeof id === "string" && !!id);
  // A shape the listing NAMES beyond the baseline is on the slide, whole listing or not: counted. "None is left" needs the whole.
  const named = readable.filter((id) => !baseline.has(id)).length;
  if (named > 0) return named;
  return total !== undefined && items.length === total && readable.length === ids.length ? 0 : "unknown";
}

/** The ids a collection queued by `queueSlideShapeIds` holds, or `undefined` when the host did not answer for all. */
export function readSlideShapeIds(shapes: PowerPoint.ShapeCollection | undefined): Set<string> | undefined {
  const items = shapes ? loadedItems(shapes) : undefined;
  const ids = items?.map((s) => loadedValue(() => s.id));
  if (!ids || ids.some((id) => typeof id !== "string" || !id)) return undefined;
  return new Set(ids as string[]);
}

/**
 * How many of `ids` a collection queued by `queueSlideShapeIds` lists, or `undefined` when the host did not answer for it.
 * Unlike `readSlideShapeIds` it does not need every listed id to be readable: a shape that landed after the
 * load was queued has none, and says nothing about the shapes that were there when it was.
 */
export function countListedIds(shapes: PowerPoint.ShapeCollection | undefined, ids: string[]): number | undefined {
  return listedAmong(shapes, ids)?.length;
}

/** Ask for the slide's top-level shape count on the NEXT sync, in the order of the commands queued so far; `undefined` when it cannot be queued. */
export function queueSlideShapeCount(getSlide: SlideThunk): { value: number } | undefined {
  try {
    return getSlide().shapes.getCount();
  } catch {
    return undefined;
  }
}

/** A queued count's number once its sync has run, or `undefined` when the host did not answer it. */
export function shapeCountOf(count: { value: number } | undefined): number | undefined {
  const n = count ? loadedValue(() => count.value) : undefined;
  return typeof n === "number" && Number.isFinite(n) && n >= 0 ? n : undefined;
}

/**
 * How many of the `ids` a delete was queued for are STILL on the slide, judged by the slide's listing taken behind the
 * delete and by the slide's shape count taken before it and behind it.
 *
 * A host that ignores `delete()` throws nothing, and a listing that answers is not a listing that is true: it can be
 * short (a count of 24 and 3 shapes listed), empty, hollow (an id that did not read), or list every shape under ids
 * that match nothing we hold. Each of those reads "nothing of ours is left" over shapes that all stayed. So the listing
 * decides only when it is COMPLETE (every id read, as many items as the count behind the delete says); the counts
 * decide otherwise, and when both answer the larger of the two stands: a shape is counted gone only when nothing
 * contradicts it. `before` less `after` is how many left the slide, whatever ids it listed them under.
 *
 * With no count to check a listing against, the listing stands as it always did (a host without `getCount`); a listing the
 * after-count contradicts, with no before-count to say how many went, vouches for none of them.
 *
 * SHAPES THAT ARRIVED BETWEEN THE COUNTS. `before` less `after` is how many left only while nothing came in: a co-author
 * who adds shapes while the deletes are queued makes it smaller, and the difference then reads as ours staying (3 added,
 * every one of ours gone: "3 stayed"). `idsBefore` is the slide's listing taken in the sync that counted `before`, read
 * as soon as that sync ran. When the after-listing is complete, a shape of ours that stayed is a shape that was in the
 * before-listing, so the count-derived answer is bounded by how many after-listed ids were: shapes that appeared after
 * the first listing are not ours and cannot be among those that stayed. (A host that lists one shape under different
 * ids in two reads cannot be told from one that gained shapes; on a slide that holds only our chart the bound then
 * lets the sweep say "gone".)
 */
export function idsStillOnSlide(
  listing: PowerPoint.ShapeCollection | undefined,
  ids: string[],
  counts: { before: number | undefined; after: number | undefined },
  idsBefore?: Set<string>,
): { stayed: number; unproven: boolean } {
  const first = idsBefore;
  const items = listing ? loadedItems(listing) : undefined;
  const readIds = items?.map((s) => loadedValue(() => s.id));
  const wellFormed = !!readIds && readIds.every((id) => typeof id === "string" && !!id);
  // Whole only when the count behind the delete answered and agrees: with no count, nothing proves the listing is the slide.
  const complete = wellFormed && counts.after !== undefined && items!.length === counts.after;
  const byListing = complete ? countListedIds(listing, ids) : undefined;
  const { before, after } = counts;
  const byCounts =
    before !== undefined && after !== undefined
      ? Math.min(
          ids.length,
          Math.max(0, ids.length - (before - after)),
          complete ? survivorsBound(readIds as string[], first, before, ids.length) : ids.length,
        )
      : undefined;
  // AN ID THE LISTING NAMES IS ON THE SLIDE, whether or not the listing is the whole slide: a positive, so it counts as stayed. Only
  // "gone" needs a listing that answered and is proven whole.
  const named = countListedIds(listing, ids) ?? 0;
  if (byListing === undefined && byCounts === undefined) {
    // NOTHING ANSWERED THAT CAN VOUCH (a listing that never answered, one whose ids did not all read, or one the count
    // contradicts, with no second count to say how many went): the ids it names stayed, and of the rest nothing is known.
    return { stayed: named, unproven: true };
  }
  return { stayed: Math.max(named, byListing ?? 0, byCounts ?? 0), unproven: false };
}

/**
 * The most of our shapes the after-listing can show staying: how many of its ids the first listing held, less the
 * shapes that were not ours (they are among those it held, if they stayed). No bound
 * (`asked`) when there is no whole first listing to compare with, or when the story it tells is not credible: the
 * shapes that were not ours (`before` less `asked`) must still be listed under their first ids, or the two listings
 * name shapes differently and a new id says nothing about whether a shape is new.
 */
function survivorsBound(listed: string[], first: Set<string> | undefined, before: number, asked: number): number {
  if (!first || first.size !== before) return asked;
  const held = listed.filter((id) => first.has(id)).length;
  const others = before - asked;
  return held >= others ? held - others : asked;
}

/**
 * Whether the listing taken behind a delete cannot be the whole slide, so it cannot say what the delete took.
 *
 * `anchorSeen` is whether the slide's listing from before the batch's first delete held the chart's anchor
 * (`ZOrderPlan.standingBefore`, read in a sync of its own). The anchor was resolved a moment ago, so a whole listing holds it: one
 * that does not (an empty read, `slideReadsEmpty`) is a host that shows less than the slide holds, and a listing taken behind
 * the delete is no more to be believed. "None of mine are listed" is then not "all of mine were removed", and a count read off
 * it is no all-clear. Only that is proof: a listing that is empty behind a delete is the truth for a slide that held only the
 * chart (and a slide that held a group lists nothing of it, though a host that lists a group's members lists them too), so an
 * empty answer alone is never judged short. Nothing known of the slide beforehand (`anchorSeen` undefined, a host below 1.8)
 * proves nothing, and is not short.
 */
export function listingIsShort(
  listing: PowerPoint.ShapeCollection | undefined,
  anchorSeen: boolean | undefined,
): boolean {
  return anchorSeen === false && !!listing && !!loadedItems(listing);
}

/**
 * Whether the listing taken behind a delete is PROVEN to be the whole slide: it answered, the slide's shape count (queued in the
 * SAME sync, so no sync is added) answered, they agree, and the chart's anchor was not missing from the read taken before the
 * delete (see `listingIsShort`). After a delete, "it is gone" may be concluded only from such a listing; a short one, an empty
 * one over a slide that held other shapes, one the count contradicts, one that never answered and one with no count to check it
 * against are all "not confirmed".
 */
export function listingIsProvenWhole(
  listing: PowerPoint.ShapeCollection | undefined,
  count: { value: number } | undefined,
  anchorSeen: boolean | undefined,
): boolean {
  const items = listing ? loadedItems(listing) : undefined;
  const total = shapeCountOf(count);
  return !!items && total !== undefined && items.length === total && anchorSeen !== false;
}

/** Which of `ids` a collection queued by `queueSlideShapeIds` lists, or `undefined` when the host did not answer for it. */
export function listedAmong(shapes: PowerPoint.ShapeCollection | undefined, ids: string[]): string[] | undefined {
  const items = shapes ? loadedItems(shapes) : undefined;
  if (!items) return undefined;
  const wanted = new Set(ids);
  return items
    .map((s) => loadedValue(() => s.id))
    .filter((id): id is string => typeof id === "string" && wanted.has(id));
}

/** The ids on a slide right now, in a sync of their own, or `undefined` when the host would not list them all. */
export async function slideShapeIds(
  context: PowerPoint.RequestContext,
  getSlide: SlideThunk,
): Promise<Set<string> | undefined> {
  const shapes = queueSlideShapeIds(getSlide);
  if (!shapes) return undefined;
  // The slide's count rides the same sync (no sync is added), so the listing can be told whole or short: see `listingWasWhole`.
  const count = queueSlideShapeCount(getSlide);
  try {
    // BOUNDED, like every sync of a draw: this one precedes the first batch, and a host that never
    // answers must not hang the pane here with nothing to say. A silence is not an answer about the
    // slide, so it too leaves the listing unread and the draw to meet the same host and name its own phase.
    await boundedSync(context, "listing the slide's shapes before drawing");
  } catch {
    // The listing is a convenience taken before the draw: a host that refuses it is a host whose
    // debris will be reported as unidentified, which is the honest answer.
    return undefined;
  }
  const ids = readSlideShapeIds(shapes);
  if (ids) {
    noteListingWhole(ids, shapeCountOf(count));
  }
  return ids;
}

/** What the slide's listing says of a shape that was not there before the draw. */
interface ListedShape extends Partial<Box> {
  id: string;
  name?: string;
  type?: string;
}

/** What `shapesAddedSince` read: the shapes new since the baseline, and the whole listing they were sorted from. */
interface AddedSince {
  added: ListedShape[];
  fresh: { ids: Set<string>; whole: boolean };
}

/**
 * The shapes on the slide now whose ids are not in `before`, with the name, type and box the listing
 * gives them, read in a context of its own; undefined when the ids are unreadable.
 *
 * ONE sync, and no null check first: a slide the host cannot resolve rejects the listing, which is
 * the same answer (nothing could be read) and costs a round-trip less on a path that is already a failure.
 */
async function shapesAddedSince(slideId: string, before: Set<string>): Promise<AddedSince | undefined> {
  try {
    return await ppRun(async (context) => {
      const slide = context.presentation.slides.getItemOrNullObject(slideId);
      const shapes = slide.shapes;
      shapes.load("items/id,items/name,items/type,items/left,items/top,items/width,items/height");
      // The slide's count rides this sync (none is added): it is what says the listing is the whole slide.
      const count = queueSlideShapeCount(() => slide);
      await boundedSync(context, "listing the slide's shapes after the failed draw");
      const items = loadedItems(shapes);
      const listed = items?.map((s) => ({
        id: loadedValue(() => s.id),
        name: loadedValue(() => s.name),
        type: loadedValue(() => s.type as string | undefined),
        left: loadedValue(() => s.left),
        top: loadedValue(() => s.top),
        width: loadedValue(() => s.width),
        height: loadedValue(() => s.height),
      }));
      if (!listed || listed.some((l) => typeof l.id !== "string" || !l.id)) return undefined;
      const all = listed as ListedShape[];
      const total = shapeCountOf(count);
      return {
        added: all.filter((l) => !before.has(l.id)),
        fresh: { ids: new Set(all.map((l) => l.id)), whole: total !== undefined && total === all.length },
      };
    });
  } catch {
    return undefined;
  }
}

const near = (a: number | undefined, b: number): boolean => typeof a === "number" && Math.abs(a - b) <= BOX_TOLERANCE;

/** Whether a listed shape lies at `b`. */
const at = (l: ListedShape, b: Box): boolean =>
  near(l.left, b.left) && near(l.top, b.top) && near(l.width, b.width) && near(l.height, b.height);

/** A queued box, and for a box of an unanswered batch the kind of shape its adder makes (a resolved batch's carries none). */
interface QueuedBox extends Box {
  expect?: "geometric" | "text" | "line";
}

const EXPECTED_TYPE: Record<string, QueuedBox["expect"]> = {
  addGeometricShape: "geometric",
  addTextBox: "text",
  addLine: "line",
};

/**
 * A box of an unanswered batch proves a listed shape only when the shape is the KIND the adder makes. A listed type the host did not
 * give is no evidence against it; one that is another kind (a picture, a table, a group) is somebody else's shape at that box.
 */
const typeFits = (l: ListedShape, b: QueuedBox): boolean =>
  !b.expect || !l.type || String(l.type).toLowerCase().includes(b.expect);

/**
 * Of the slide's new shapes, the ones this draw provably made: an engine part name and the box of a
 * queued shape. AMBIGUITY PROVES NOTHING: when more new shapes lie at a box than the draw queued
 * there (a co-author's copy of a part, dropped on it), none of them is taken, because nothing says
 * which is which. A placeholder is never a part. Returns the proven ids and how many new shapes had no proof.
 */
function proveByBox(added: ListedShape[], queued: QueuedBox[]): { proven: string[]; unproven: number } {
  const byCell = new Map<number, QueuedBox[]>();
  for (const b of queued) {
    const cell = Math.floor(b.left);
    const cellBoxes = byCell.get(cell) ?? [];
    cellBoxes.push(b);
    byCell.set(cell, cellBoxes);
  }
  const boxesAt = (l: ListedShape): QueuedBox[] => {
    if (typeof l.left !== "number") return [];
    const cell = Math.floor(l.left);
    return [cell - 1, cell, cell + 1].flatMap((c) => byCell.get(c) ?? []).filter((b) => at(l, b) && typeFits(l, b));
  };
  const candidates = added
    .filter(
      (l) => typeof l.name === "string" && isEngineName(l.name) && String(l.type ?? "").toLowerCase() !== "placeholder",
    )
    .map((l) => ({ l, boxes: boxesAt(l) }))
    .filter((c) => c.boxes.length);
  const rivals = new Map<number, ListedShape[]>();
  for (const { l } of candidates) {
    const cell = Math.floor(l.left as number);
    const sameCell = rivals.get(cell) ?? [];
    sameCell.push(l);
    rivals.set(cell, sameCell);
  }
  const proven = candidates
    .filter(({ l, boxes }) => {
      const cell = Math.floor(l.left as number);
      const sharing = [cell - 1, cell, cell + 1].flatMap((c) => rivals.get(c) ?? []).filter((o) => at(o, boxes[0]));
      return sharing.length <= boxes.length;
    })
    .map(({ l }) => l.id);
  return { proven, unproven: added.length - proven.length };
}

/** The smallest gap, in points, between a new engine-named shape's box and any eligible queued box: a diagnosis, never a decision. */
function nearestBox(added: ListedShape[], queued: Box[]): number | undefined {
  let best: number | undefined;
  for (const l of added) {
    if (typeof l.name !== "string" || !isEngineName(l.name)) continue;
    for (const b of queued) {
      const gap = Math.max(
        Math.abs((l.left ?? Infinity) - b.left),
        Math.abs((l.top ?? Infinity) - b.top),
        Math.abs((l.width ?? Infinity) - b.width),
        Math.abs((l.height ?? Infinity) - b.height),
      );
      if (Number.isFinite(gap) && (best === undefined || gap < best)) best = Math.round(gap * 1000) / 1000;
    }
  }
  return best;
}

/**
 * What a draw that threw left on its slide.
 *
 * The ids the draw read back are always in the answer. When the slide's listing before the draw is
 * in hand and it can be read again, the shapes it added are examined: those with an engine name and
 * the exact box of a part the draw queued (and no id read back to say otherwise) are the draw's and
 * are named too. Every other new shape (a co-author's, or one the host changed beyond recognition)
 * is NOT named; it is counted in `unidentified` and stays.
 *
 * `unidentified` is what that leaves unaccounted for. With the listing unreadable it is the shapes the
 * draw queued whose ids never came back, an upper bound; with it readable, the new shapes that no
 * evidence ties to this draw, also an upper bound on what it left.
 */
export async function identifyDrawDebris(
  slideId: string | undefined,
  before: Set<string> | undefined,
  drawn: PowerPoint.Shape[],
  /**
   * The draw failed by the host not answering, and the caller trusts a listing read AFTER the silence over what the draw's batches were told
   * before it (a host that stops answering can lose what it acknowledged): a fresh listing proven whole then clears the shapes of
   * committed batches whose ids never came back, instead of leaving them "up to N". Not otherwise: a listing the host has hollowed
   * out that agrees with its own empty count is no evidence against a batch that answered.
   */
  trustFreshListing = false,
  /** Ids of shapes that are the draw's by their own id (the group its addGroup made, listed on the slide), not read off a drawn shape. */
  alsoOurs: readonly string[] = [],
): Promise<DrawDebris> {
  const readable = drawn
    .map((s) => loadedValue(() => s.id))
    .filter((id): id is string => typeof id === "string" && !!id);
  const named = new Set([...readable, ...alsoOurs]);
  const read = slideId && before ? await shapesAddedSince(slideId, before) : undefined;
  const added = read?.added;
  if (added) {
    const unnamed = drawn.filter((s) => !named.has(loadedValue(() => s.id) as string));
    const queued: QueuedBox[] = unnamed
      .filter((s) => resolvedShapes.has(s))
      .map((s) => queuedBoxes.get(s))
      .filter((b): b is Box => !!b);
    // The boxes of batches the host never answered: the shapes may be there. Each box still proves at most one shape.
    const unanswered: QueuedBox[] = unnamed
      .filter((s) => !resolvedShapes.has(s) && unansweredShapes.has(s))
      .flatMap((s) => {
        const box = queuedBoxes.get(s);
        const expect = EXPECTED_TYPE[queuedAdder.get(s) ?? ""];
        return box && expect ? [{ ...box, expect }] : [];
      });
    const candidates = added.filter((l) => !named.has(l.id));
    const { proven, unproven } = proveByBox(candidates, [...queued, ...unanswered]);
    trace("insert", "sorted the shapes a failed draw may have added by what proves them the draw's", {
      queued: drawn.length,
      readBack: readable.length,
      added: added.length,
      provenByBox: proven.length,
      unidentified: unproven,
      // WHY a new shape was not proven, which "provenByBox 0, unidentified 10" could not say: how many boxes were eligible to prove
      // anything (a resolved batch's, and an unanswered one's with the kind its adder makes), how many of the new shapes carry an engine
      // part name, and how far the nearest eligible box lay from the nearest such shape (0 is a match; absent is no box at all).
      boxesResolved: queued.length,
      boxesUnanswered: unanswered.length,
      engineNamed: candidates.filter((l) => typeof l.name === "string" && isEngineName(l.name)).length,
      nearestBox: nearestBox(candidates, [...queued, ...unanswered]),
    });
    // A LISTING THAT SHOWS LESS THAN THE DRAW COMMITTED CANNOT CLEAR THE REST. A shape of a batch whose sync
    // resolved (or was refused with the one answer that says it committed) and whose id never came back is on the
    // slide, so a listing that does not hold it (an empty one beside an empty baseline, or a short one) has no
    // evidence about it: it is counted, as the shapes the listing is unable to rule out. Up to, never a number to delete by.
    const committed = drawn.filter(
      (s) => resolvedShapes.has(s) && !named.has(loadedValue(() => s.id) as string),
    ).length;
    // After a silence only (`trustFreshListing`): a listing proven whole (its count agrees, read in the same sync) is evidence about a shape
    // that is NOT on it too: a committed shape whose id never came back and that the whole slide does not list is not there, whatever
    // its batch was told. Nothing is "up to" then. (A short baseline can only make an old shape look new, never hide a new one.)
    const unseen = trustFreshListing && read.fresh.whole ? 0 : Math.max(0, committed - (proven.length + unproven));
    return {
      ids: [...new Set([...readable, ...alsoOurs, ...proven])],
      unidentified: unproven + unseen,
      fresh: read.fresh,
    };
  }
  trace("insert", "could not tell from the slide which shapes a failed draw added", {
    queued: drawn.length,
    readBack: readable.length,
    listed: "unreadable",
  });
  return { ids: [...new Set([...readable, ...alsoOurs])], unidentified: Math.max(0, drawn.length - readable.length) };
}
