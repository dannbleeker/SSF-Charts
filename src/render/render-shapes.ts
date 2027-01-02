/**
 * Drawing a scene's shapes onto a slide in batches, pictures included.
 */
import { estimateOfficeShapes, officeShapesOf, type Scene } from "../core/scene";
import { errorText } from "./office-error-text";
import { trace } from "../core/trace";
import type { InsertOptions, SlideThunk } from "./render-types";
import { canInsertPicture } from "./host-support";
import { GROUP_NAME } from "./chart-tags";
import { frameOrigin } from "./frame-origin";
import { addNode } from "./shape-draw";
import {
  loadIdsOf,
  noteRefusedBatch,
  notePictureCleanup,
  queueSlideShapeCount,
  queueSlideShapeIds,
  recordQueuedBoxes,
  settleBatch,
  type PictureCleanup,
} from "./draw-debris";
import { throwIfStopped, withStopGrace } from "./run-stop";
import { forgetShapesDrawnOn, notePictureRefused, shapesDrawnOnSlide, slideKeyFor } from "./run-state";
import {
  boundedSync,
  idleSinceLastAnswer,
  isTimeout,
  lastAnsweredCall,
  lastAnsweredMs,
  withTimeout,
} from "./host-deadline";
import { BATCH_TIMEOUT_MS, READBACK_TIMEOUT_MS, STOP_GRACE_MS } from "./host-timing";
import { nextBatchSize, noteShapeMs, startBatchSize } from "./batch-pace";
import { assertDrawable } from "./scene-limit";
import { pushAll } from "../core/agg";

/**
 * Ceiling on the base64 payload handed to one sync: a guard, not a measured host limit (the real cap is undocumented, office-js #225).
 * 4 MB is ~30x the worst payload this engine makes (measured: 0.11 MB for a full-slide 960x540pt violin at 4x), so it fires only for a
 * pathological custom size, and crossing it emits a greppable code instead of degrading quietly.
 */
const MAX_PICTURE_BASE64 = 4_000_000;

/**
 * Strips the three base64 spellings in circulation (`data:image/png;base64,AAAA`, `image/png;base64,AAAA`, bare) to the bare payload
 * Office.js wants. It splits on the LAST comma, not on a `data:` prefix, because the middle form has no scheme.
 */
function barePng(png: string): string {
  const comma = png.lastIndexOf(",");
  return comma >= 0 ? png.slice(comma + 1) : png;
}

/**
 * Whether this insert should draw ONE picture instead of the scene's nodes. It re-checks the requirement set so a caller that passes
 * a payload on a 1.4 host still degrades, and logs a specific code on each fallback because the chart then silently appears as shapes.
 */
function wantsPicture(opts: InsertOptions, scene: Scene): boolean {
  const png = opts.pictureBase64;
  if (!png) return false;
  if (!canInsertPicture()) {
    console.warn(`PC-IMG-NO-1.8 host lacks PowerPointApi 1.8 (ShapeFill.setImage) — inserted native shapes instead.`);
    return false;
  }
  const bytes = barePng(png).length;
  if (bytes > MAX_PICTURE_BASE64) {
    console.warn(
      `PC-IMG-TOOBIG picture payload ${bytes} B over the ${MAX_PICTURE_BASE64} B guard ` +
        `(chart ${scene.width}x${scene.height}pt) — inserted native shapes instead.`,
    );
    return false;
  }
  return true;
}

/**
 * Shapes committed per sync, on EVERY slide. PowerPoint on the web stops answering when a batch is too big, and the sync never settles
 * (measured 2026-12-23: 40 shapes in ONE sync gave no answer within 45 s on 5 of 5 Updates; the same 40 in batches of 10 landed every
 * time). A caller may pass `shapesPerSync` to go smaller; nothing passes a larger one.
 *
 * Ten is the CEILING, not the start: a draw begins at three shapes and the size follows the time per shape the last sync measured
 * (`batch-pace.ts`), because on a slide of 60 to 120 shapes the first batch of ten never answered. A batch costs more the more this run
 * has already drawn on the target (`shapesDrawnOn`; measured over 2,917 batches of ten: 3886 ms with none there, 13995 ms at 21-50).
 */
export const SHAPES_PER_SYNC = 10;

/**
 * Did this chart take more than one sync to draw? Then the proxies from every batch but the last are older than the sync that groups
 * them, and PowerPoint on the web answers `InvalidParam passed to GetItem(id)` for those. One re-read of the slide's shapes avoids
 * losing the group and the config tag.
 */
function spansBatches(created: PowerPoint.Shape[], opts: InsertOptions): boolean {
  return created.length > (opts.shapesPerSync ?? SHAPES_PER_SYNC);
}

/**
 * Should this chart re-read the slide's shapes before it is grouped and tagged? Yes for any chart that will be grouped, and for one
 * that crosses a sync boundary.
 *
 * The web host refuses a creation proxy for `addGroup` whatever its age (`InvalidParam passed to GetItem(id)`, 5010), and the failed
 * group takes the tag with it (`target.tags` comes back undefined). Gating the refresh on `spansBatches` alone left single-batch charts
 * ungrouped (measured over the archive: 23% grouped with one batch, 78% with several).
 *
 * A short or empty re-read is asked again after a settle delay (`REREAD_RETRY_MS`, up to `REREAD_ATTEMPTS`); if it is still empty the
 * chart is left ungrouped and keeps its config through `created` and a parts list. `created` is NOT the fallback group members,
 * because the host refuses it for `addGroup`.
 *
 * The cost is a round trip per single-batch chart on the live insert path, taken deliberately. `spansBatches` stays in the OR for a
 * chart that is not groupable but crosses a sync (a single degraded picture), since tagging uses a proxy across a sync too.
 */
export function needsPreGroupRefresh(created: PowerPoint.Shape[], opts: InsertOptions, hasPicture = false): boolean {
  // The test `groupAndTagAll` uses for what is groupable, so the two cannot drift apart.
  const willGroup = opts.group !== false && created.length > 1;
  return willGroup || spansBatches(created, opts) || hasPicture;
}

/**
 * Draw the whole scene as ONE picture: a rectangle the size of the chart frame, filled with the caller's PNG. Returns the shape, or
 * `[]` when the host refused; the caller then draws native shapes in the SAME context, which is safe because this sync carries only
 * this shape's own commands. A host that never answers ends the draw, as a batch of shapes does.
 *
 * The `try` encloses the queueing calls too: `setImage` is absent on a pre-1.8 host, so the property access itself can throw.
 */
async function renderPictureShape(
  context: PowerPoint.RequestContext,
  getSlide: SlideThunk,
  scene: Scene,
  opts: InsertOptions,
  /** The draw's sink: when the host refuses the picture, what the cleanup of its rectangle can say is kept against it. */
  sink?: PowerPoint.Shape[],
): Promise<PowerPoint.Shape[]> {
  const cleanup: PictureCleanup = {};
  const left = opts.left ?? 60;
  const top = opts.top ?? 90;
  let shape: PowerPoint.Shape | undefined;
  try {
    const shapes = recordQueuedBoxes(getSlide().shapes);
    shape = shapes.addGeometricShape(PowerPoint.GeometricShapeType.rectangle, {
      left,
      top,
      width: scene.width,
      height: scene.height,
    });
    // Named like a chart group, so the Selection Pane reads the same either way.
    shape.name = GROUP_NAME;
    (shape.fill as unknown as { setImage(b64: string): void }).setImage(barePng(opts.pictureBase64!));
    // Whether a picture fill keeps the outline suppressed is UNVERIFIED on a real host. It sits inside the try so a rejection
    // degrades to shapes rather than landing with a stray border.
    shape.lineFormat.visible = false;
    // The id on this sync, as every native batch does: the pre-group re-read joins on it, and an `id` that no load named throws
    // `PropertyNotLoaded`.
    shape.load("id");
    await withTimeout(settleBatch(context.sync(), [shape]), READBACK_TIMEOUT_MS, "inserting the picture");
    return [shape];
  } catch (err) {
    // No answer is not a refusal: the picture may land yet, so nothing is drawn beside it, and the failed draw's own clean-up looks for it.
    if (shape && isTimeout(err)) {
      noteRefusedBatch([shape], err);
      sink?.push(shape);
      throw err;
    }
    console.warn(
      `PC-IMG-REFUSED host rejected the picture insert — inserting native shapes instead. ${errorText(err)}`,
    );
    // Best-effort cleanup. Whether the rectangle survived is ambiguous (a rejected sync may discard its whole batch, or commands
    // queued before the failing one may land), so try to delete, ignore the outcome, and never let it mask the fallback.
    try {
      shape?.delete();
      // The slide's listing and count ride the cleanup's own sync: "the rectangle is gone" is said only from a listing that
      // answered and is proven whole (this path costs a refused picture two reads, and a picture that works none).
      if (shape && cleanup) {
        cleanup.attempted = true;
        cleanup.listing = queueSlideShapeIds(getSlide);
        cleanup.count = queueSlideShapeCount(getSlide);
      }
      await boundedSync(context, "clearing a refused picture", READBACK_TIMEOUT_MS);
    } catch {
      /* nothing landed, or the context is poisoned */
      // Whether the rectangle went is not known: it is not said to have.
      if (shape && cleanup) {
        cleanup.attempted = true;
        cleanup.unanswered = true;
      }
    }
    // Only when a rectangle was queued (something to clean up), and only for a caller that owns the answer (it gave a sink).
    if (sink && cleanup.attempted) notePictureCleanup(sink, cleanup);
    return [];
  }
}

/** One queued add per SHAPE: a node that becomes many (a polygon's edges, a pie slice's fan) is cut into its pieces. */
function drawSteps(
  scene: Scene,
  left: number,
  top: number,
  opts: InsertOptions,
): ((shapes: PowerPoint.ShapeCollection) => PowerPoint.Shape[])[] {
  const steps: ((shapes: PowerPoint.ShapeCollection) => PowerPoint.Shape[])[] = [];
  for (const n of scene.nodes) {
    const pieces = officeShapesOf(n);
    for (let piece = 0; piece < pieces; piece++) steps.push((sh) => addNode(sh, n, left, top, opts, piece, 1));
  }
  return steps;
}

/** The scene as its one picture; empty where the host refused it, and the nodes are drawn instead, in this same context. */
async function drawAsPicture(
  context: PowerPoint.RequestContext,
  getSlide: SlideThunk,
  scene: Scene,
  opts: InsertOptions,
  onBatch?: (sending: number, total: number) => void,
  sink?: PowerPoint.Shape[],
): Promise<PowerPoint.Shape[]> {
  // One unit of work, so a progress bar does not sit at zero and then jump.
  onBatch?.(1, 1);
  const picStartedAt = Date.now();
  await getSlide.prove?.();
  // As before each batch of shapes: nothing is queued after a Stop.
  throwIfStopped();
  const picture = await renderPictureShape(context, getSlide, scene, opts, sink);
  if (picture.length) {
    trace("draw", "drew the chart as one picture", {
      ms: Date.now() - picStartedAt,
      nodes: scene.nodes.length,
      shapes: estimateOfficeShapes(scene),
    });
    if (sink) pushAll(sink, picture);
    return picture;
  }
  trace("draw", "the picture was refused — drawing the nodes instead", { ms: Date.now() - picStartedAt });
  return [];
}

/**
 * Render a scene onto a slide, committing in small batches. This forfeits all-or-nothing (a failure strands a partial chart), which
 * buys the chart arriving at all; the `sink` holds what landed even on failure, so a caller can clean up. `opts.pictureBase64`
 * short-circuits to one picture (`wantsPicture`, `renderPictureShape`).
 */
export async function renderShapesChunked(
  context: PowerPoint.RequestContext,
  getSlide: SlideThunk,
  scene: Scene,
  opts: InsertOptions,
  onBatch?: (sending: number, total: number) => void,
  /**
   * Filled with every shape this call creates, as it creates them. The return value exists only if the whole render succeeded, but
   * every batch before a stalled one is committed, so a caller that deleted the old chart first needs this to clean up the partial one.
   */
  sink?: PowerPoint.Shape[],
): Promise<PowerPoint.Shape[]> {
  assertDrawable(scene);
  const picture = wantsPicture(opts, scene) ? await drawAsPicture(context, getSlide, scene, opts, onBatch, sink) : [];
  if (picture.length) return picture;
  // Handed a picture and drawing shapes: the pane must not say a picture went in (`wantsPicture` said why, in the console).
  if (opts.pictureBase64) notePictureRefused(true);
  const { dx: left, dy: top } = frameOrigin(opts);
  /** The most a sync may carry: ten, or what a caller asked for to go smaller (a caller's own size is also where it starts). */
  const ceiling = opts.shapesPerSync ?? SHAPES_PER_SYNC;
  /** Small first, then the time per shape the last batch measured decides (`batch-pace.ts`); a slide this run has timed starts from that. */
  let batchSize = opts.shapesPerSync ?? startBatchSize(slideKeyFor(opts, getSlide), ceiling);
  // The sink IS the accumulator when one was passed, so a throw leaves the caller holding exactly what got drawn.
  const created: PowerPoint.Shape[] = sink ?? [];
  // SHAPES, not nodes: one node can be many shapes (a wedge is a fan of triangles or, for a ring, rectangles (`officeShapesOf` counts them); a polygon is one line per edge), so
  // slicing nodes by batchSize flooded the host. Such a node is cut into its shapes: whole, a pie slice put 22 in the first
  // sync, which the web host never answered.
  const steps = drawSteps(scene, left, top, opts);

  const total = estimateOfficeShapes(scene);
  let sent = 0;
  let s = 0;
  // Which batch this is. `created` can arrive as a non-empty sink, so its length
  // is not a batch counter.
  let batchNo = 0;
  /** The previous batch's sync duration — the number differencing could not give. */
  let prevBatchMs: number | undefined;
  /** What THIS call has banked and under which key, so the first batch's shapes can move to the real slide key once the host names it. */
  let bankedHere = 0;
  let bankedUnder: string | undefined;
  /** What the final batch drew — so its `settled` line can report a size, not just a time. */
  let lastDrew = 0;
  while (s < steps.length) {
    // The stop check goes here: committed batches are on the slide and a sync in flight cannot be recalled, so "stop" means "queue
    // nothing further". It throws rather than returns, because callers already sweep a render that did not finish; a return would report
    // a half-drawn chart as rendered, group it and tag it.
    //
    // The slide may have moved in the deck since the last batch, and Stop may be pressed while it is asked.
    await getSlide.prove?.();
    throwIfStopped();
    // Fresh slide proxy per batch: a proxy held across the previous sync may have
    // been rewritten to an unusable getItem(id) — see SlideThunk.
    // Every shape added here is remembered by its box, so a failed draw's sweep can tell the draw's
    // own shapes on the slide from a co-author's (`identifyDrawDebris`).
    const shapes = recordQueuedBoxes(getSlide().shapes);
    batchNo++;
    const before = created.length;
    // At least one step, then keep going while under budget.
    do {
      pushAll(created, steps[s++](shapes));
    } while (s < steps.length && created.length - before < batchSize);
    // Read each shape's id back on the batch's own sync (free): it lets a later re-fetch find these exact shapes, where "the last N on
    // the slide" is false on a slide the user is looking at. Every shape, the anchor included: running one shape behind to leave the
    // anchor unresolved for the tag write was built and measured at no effect on the host it was for.
    loadIdsOf(created.slice(before));
    // Deliberately NOT writing the config tag on `created[0]` in this same sync. It looks like the one window the web host honours (a
    // proxy several batches old is refused, a fresh one has its tags collection), but the tag would then sit on the anchor beside the
    // group's: the deck scan counts one chart twice and an in-place update can pick the wrong one (a chart the user dragged went 277pt
    // wrong in tests). The `tags-on-fresh-shape` probe behind the premise has not answered since it began failing to resolve its own
    // slide, so the premise is unconfirmed. A chart that teleports on every desktop edit is worse than one not re-editable on the web.
    sent += created.length - before;
    const upTo = Math.min(sent, total);
    // Reported BEFORE the sync: the sync is where a bad host stops answering, so this number must be on screen WHILE we wait.
    onBatch?.(upTo, total);
    // `batch issued` is written before its sync, so it says the batch was ISSUED, not committed: a line named "committed" there
    // claimed the batch a stall killed had committed. The commit has no line of its own (the next batch's `issued` implies it, and the
    // last one's is the draw returning). `idleMs` and `afterAnswering` (the call answered just before) are on the FIRST batch only:
    // a later batch's predecessor is always the batch before it.
    // Recorded on every batch, stalled or not: what this run already put on THIS slide (`onSlide`, the input to the quadratic
    // per-slide cost) and the previous batch's duration.
    //
    // Keyed on the slide the caller named, else on a `(visible)` sentinel. The key is emitted beside the count so a reader can see a
    // total accumulating across more than one slide. It matters beyond tidiness: `slideHoldsOnlyChart` reads this counter to decide
    // whether an empty read of a slide is believable, and that authorises deleting the user's slide, so a chart banked under the
    // sentinel would answer ZERO for a slide this run had just filled. The id is free from the second batch on (`insertSceneIntoSlide`
    // queues `slide.load("id")`); `slideKeyFor` reads it through `loadedValue` because a load nobody queued throws
    // `PropertyNotLoaded`. The first batch is retagged onto the real key once the host names it.
    const slideKey = slideKeyFor(opts, getSlide);
    if (bankedUnder !== undefined && bankedUnder !== slideKey && bankedHere > 0) {
      // Only this call's own shapes move: the sentinel is shared, so its whole total would steal another draw's count.
      forgetShapesDrawnOn(bankedUnder, bankedHere);
      shapesDrawnOnSlide.set(slideKey, (shapesDrawnOnSlide.get(slideKey) ?? 0) + bankedHere);
      trace("draw", "moved this draw's shape count onto the slide the host finally named", {
        from: bankedUnder,
        to: slideKey,
        shapes: bankedHere,
      });
    }
    trace("draw", "batch issued", {
      upTo,
      total,
      onSlide: shapesDrawnOnSlide.get(slideKey) ?? 0,
      onSlideKey: slideKey,
      ...(prevBatchMs === undefined ? {} : { prevBatchMs }),
      ...(batchNo === 1
        ? {
            idleMs: Math.round(idleSinceLastAnswer()),
            afterAnswering: lastAnsweredCall ?? "nothing yet",
            afterAnsweringMs: lastAnsweredMs,
          }
        : {}),
    });
    const batchStarted = Date.now();
    // Budget per BATCH, not per chart: a stalled host must still be caught.
    try {
      // A Stop pressed while the host is silent on the batch is not held for its whole budget.
      await withStopGrace(
        withTimeout(
          settleBatch(context.sync(), created.slice(before)),
          BATCH_TIMEOUT_MS,
          `drawing shapes ${upTo - (created.length - before) + 1}-${upTo} of ${total}`,
        ),
        STOP_GRACE_MS,
      );
    } catch (err) {
      // The deadline is ours, not the host's: the sync inside it has not answered and may still land. Said here because `settleBatch`
      // only sees what the sync itself says (measured 2026-12-23: ten shapes landed after a given-up batch and none was proven the draw's).
      noteRefusedBatch(created.slice(before), err);
      throw err;
    }
    prevBatchMs = Date.now() - batchStarted;
    // A slow or crowded slide: send fewer next time, so the next batch does not run into the host's own limit. Real PowerPoint for
    // the web, 2026-12-23: 27 s for ten shapes, then 45 s for the next. Never raised back within this draw.
    batchSize = nextBatchSize(batchSize, created.length - before, prevBatchMs, ceiling);
    noteShapeMs(slideKey, created.length - before, prevBatchMs);
    shapesDrawnOnSlide.set(slideKey, (shapesDrawnOnSlide.get(slideKey) ?? 0) + (created.length - before));
    bankedHere += created.length - before;
    bankedUnder = slideKey;
    lastDrew = created.length - before;
  }
  // The last batch is timed too: `prevBatchMs` is otherwise read only by the NEXT batch's `issued` line, so a chart that fits in one
  // batch was never timed. `onSlideAfter` is an AFTER count: on a single-batch draw the count is still banked under the sentinel, so a
  // before-value would be a fabricated zero. `drew` lets a reader subtract, after checking `onSlideKey`.
  if (prevBatchMs !== undefined && batchNo > 0)
    trace("draw", "last batch settled", {
      batchNo,
      total,
      drew: lastDrew,
      onSlideAfter: bankedUnder === undefined ? 0 : (shapesDrawnOnSlide.get(bankedUnder) ?? 0),
      onSlideKey: bankedUnder ?? "(never named)",
      ms: prevBatchMs,
    });
  return created;
}
