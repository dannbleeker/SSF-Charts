/**
 * Drawing a scene's shapes onto a slide in batches, pictures included.
 */
import { estimateOfficeShapes, type Scene } from "../core/scene";
import { errorText } from "./office-error-text";
import { trace } from "../core/trace";
import type { InsertOptions, SlideThunk } from "./render-types";
import { canInsertPicture } from "./host-support";
import { GROUP_NAME } from "./chart-tags";
import { frameOrigin } from "./frame-origin";
import { addNode, addPolygonEdges } from "./shape-draw";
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
import { throwIfStopped } from "./run-stop";
import { forgetShapesDrawnOn, notePictureRefused, shapesDrawnOnSlide, slideKeyFor } from "./run-state";
import { idleSinceLastAnswer, lastAnsweredCall, lastAnsweredMs, withTimeout } from "./host-deadline";
import { BATCH_TIMEOUT_MS } from "./host-timing";
import { MIN_BATCH, nextBatchSize, noteShapeMs, startBatchSize } from "./batch-pace";
import { assertDrawable } from "./scene-limit";
import { pushAll } from "../core/agg";

/**
 * Ceiling on the base64 payload handed to one sync — a GUARD, not a limit we
 * measured on the host. The real cap is undocumented (office-js #225 is fixed
 * with no published threshold), and `BATCH_TIMEOUT_MS`'s rationale ("the budget
 * measures a batch we know the host can swallow") stops holding for a
 * multi-megabyte payload.
 *
 * 4 MB is ~30x the worst payload this engine actually produces. Measured across
 * all 25 kinds at the shipping 480x300pt frame, 2x oversample: 20-58 KB base64
 * (median 31.5 KB); at 4x: 48-133 KB; a full-slide 960x540pt violin at 4x —
 * the densest kind at the largest sane frame — is 0.11 MB. So this fires only
 * for a pathological custom width/height, which is exactly why crossing it
 * emits a specific, greppable code rather than degrading quietly.
 */
const MAX_PICTURE_BASE64 = 4_000_000;

/**
 * Normalise any of the three base64 spellings in circulation to the bare
 * payload Office.js wants:
 *   - `data:image/png;base64,AAAA`  (a browser `canvas.toDataURL`)
 *   - `image/png;base64,AAAA`       (what skill/scripts/render-pptx.mjs passes
 *                                    to pptxgen — no `data:` scheme)
 *   - `AAAA`                        (already bare)
 * Splitting on the LAST comma rather than testing for a `data:` prefix is what
 * makes the middle form work; a `startsWith("data:")` guard would hand the host
 * a payload with `image/png;base64,` still glued to the front.
 */
function barePng(png: string): string {
  const comma = png.lastIndexOf(",");
  return comma >= 0 ? png.slice(comma + 1) : png;
}

/**
 * Whether this insert should draw ONE picture instead of the scene's nodes.
 *
 * Re-checks the requirement set even though callers are expected to, so a caller
 * that passes a payload on a 1.4 host still degrades instead of poisoning the
 * sync. Over-budget payloads and the unsupported host both log a specific code
 * before falling through, because the fallback is otherwise invisible: the chart
 * appears, just made of shapes.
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
 * Shapes committed per sync, on EVERY slide: the one the user is looking at, an
 * off-screen slide an update parked the view away from, a demo or agenda slide.
 *
 * PowerPoint on the web stops answering when a batch is too big, and when it does
 * the sync never settles and nothing lands. Measured on the real host
 * (2026-12-23, a quiet machine, the default stacked chart of 40 shapes redrawn
 * onto a slide the view had been moved away from):
 *
 *     40 shapes in ONE sync          no answer within 45 s: 5 of 5 Updates, every Explode
 *     the same 40 in batches of 10   landed every time (3.0, 5.5, 7.8, 10.1 s)
 *
 * An off-screen slide used to be given 40 (`SHAPES_PER_SYNC_OFFSCREEN` and
 * `OFFSCREEN_BATCH`, both gone), on the belief that a slide nobody sees is not
 * painted. That may hold for an empty new slide (the demo deck ran that way), but
 * a redraw lands on a slide that carried the chart it replaces, and there 40 never
 * answered. One number for every path is the rule the evidence supports. The saving the 40 was chosen for (fewer round-trips) was
 * measured at nil: a sync costs about 5 ms and a batch of ten about 5 s. So there
 * is one number. A caller may still pass `shapesPerSync` to go SMALLER (a test
 * does); nothing in the product passes a larger one.
 *
 * Ten is the CEILING, not the start: a draw begins at three shapes and the size follows the time per shape the last sync measured (`batch-pace.ts`),
 * because on a slide of 60 to 120 shapes the first batch of ten never answered. Ten is under the last known-good (18) and coarse enough that the
 * round-trips disappear next to the drawing. What does cost is what THIS RUN has already drawn
 * on the target (`shapesDrawnOn`): over 2,917 batches of ten, 3886 ms with none
 * there, 5490 ms at 1-20, 13995 ms at 21-50.
 */
export const SHAPES_PER_SYNC = 10;

/**
 * Did this chart take more than one sync to draw?
 *
 * If it did, the proxies from every batch but the last are older than the
 * sync that is about to group them, and PowerPoint on the web answers
 * `InvalidParam passed to GetItem(id)` for exactly those. One re-read of the
 * slide's shapes costs a round trip; not doing it costs the chart its group
 * AND its config tag, which is the difference between a chart the pane can
 * re-open and a pile of shapes.
 */
function spansBatches(created: PowerPoint.Shape[], opts: InsertOptions): boolean {
  return created.length > (opts.shapesPerSync ?? SHAPES_PER_SYNC);
}

/**
 * Should this chart re-read the slide's shapes before it is grouped and tagged?
 *
 * **YES FOR ANY CHART THAT WILL BE GROUPED**, and until 2026-08-16 it was yes
 * only for a chart that spanned batches. That gate is what made a small chart
 * un-groupable on PowerPoint for the web, and the archive is unambiguous — 41
 * rounds, 537 draws:
 *
 *     spanned batches   452 draw(s),  353 grouped = 78%
 *     one batch only    214 draw(s),   49 grouped = 23%
 *
 * (First reported as 333/333 = 100%, which was a bug in the pooling function
 * rather than a fact: it dropped every `not grouping` decline from both arms.
 * The separation survived the correction; the absolutes did not.)
 *
 * A single-batch chart never refreshed, so `addGroup` got the raw `created`
 * proxies, and this host refuses those: `InvalidParam passed to GetItem(id)`,
 * 5010. The failed group then takes the tag with it — `target.tags` comes back
 * undefined, 155 times out of 155 across the archive, every one immediately
 * after a 5010 group.
 *
 * `spansBatches` was never wrong about its own case; it was too narrow. Its
 * reasoning is about proxies aged across a sync boundary, and it missed that
 * this host refuses a creation proxy for `addGroup` **whatever its age**.
 *
 * **WHY THE OLD GATE EXISTED, and why the objection has weakened.** Asking for a
 * re-read a chart did not need was "a way to LOSE a group, not gain one",
 * because this host answers a re-read short or empty and an empty answer used to
 * mean "group nothing". Two things protect that now: a short or empty answer is
 * asked AGAIN after a settle delay (`REREAD_RETRY_MS`, up to `REREAD_ATTEMPTS`
 * times). If it is still empty the chart is left ungrouped and keeps its config
 * through `created` and a parts list.
 *
 * This used to say that an empty answer falls back to `created` FOR THE GROUP
 * (`chooseGroupMembers`). It does not: that fallback was tried on 2026-08-16
 * and taken out, because this host refuses `created` for `addGroup`, and the
 * function now declines. Corrected 2026-12-15.
 *
 * **The cost is a round trip per single-batch chart on the live insert path**,
 * which is the path a user waits on. Taken deliberately: a chart that cannot be
 * grouped loses its config three times in four, and an insert 0.1s slower beats
 * one the pane cannot re-open.
 *
 * `spansBatches` stays in the OR for the chart that is NOT groupable but still
 * crosses a sync boundary — a single degraded picture is the case — because the
 * stale-proxy trap is a property of using a proxy across a sync, and tagging
 * does that too.
 */
export function needsPreGroupRefresh(created: PowerPoint.Shape[], opts: InsertOptions, hasPicture = false): boolean {
  // The same test `groupAndTagAll` uses to decide what is groupable, so the two
  // cannot drift apart — a chart that will be grouped is exactly the chart that
  // needs fresh handles to be grouped WITH.
  const willGroup = opts.group !== false && created.length > 1;
  return willGroup || spansBatches(created, opts) || hasPicture;
}

/**
 * Draw the whole scene as ONE picture: a rectangle the size of the chart frame,
 * its fill set to the caller's PNG. Returns the single shape, or `[]` when the
 * host refused — the caller then falls through to the native-shape path in the
 * SAME request context, which is safe because this sync carries only this
 * shape's own queued commands (tags come later by design, and
 * updateChartsInSlides renders charts one at a time).
 *
 * The `try` encloses the QUEUEING calls, not just the `await`. Office.js proxy
 * setters do not throw synchronously as a rule, but `setImage` is absent
 * outright on a pre-1.8 host, so the property access itself can throw — and a
 * throw outside the try would take the whole insert down instead of degrading.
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
    const shapes = getSlide().shapes;
    shape = shapes.addGeometricShape(PowerPoint.GeometricShapeType.rectangle, {
      left,
      top,
      width: scene.width,
      height: scene.height,
    });
    // Named like a chart group, so the Selection Pane reads the same either way.
    shape.name = GROUP_NAME;
    (shape.fill as unknown as { setImage(b64: string): void }).setImage(barePng(opts.pictureBase64!));
    // A picture-filled shape must not wear PowerPoint's default outline.
    // UNVERIFIED on a real host: every existing precedent for this assignment is
    // a solid-fill shape, and whether a PictureAndTexture fill keeps the outline
    // suppressed is not knowable from the typings. Wrapped with the rest, so if
    // the host rejects it the whole picture degrades to shapes rather than
    // landing with a stray border.
    shape.lineFormat.visible = false;
    // The id, on this sync, as every native batch does (`created[k].load("id")`
    // below). Without it the picture's proxy has no id the pre-group re-read can
    // join on: it read `id` off a proxy no load had named, which is
    // `PropertyNotLoaded` on a host, the re-read faulted, and the picture was
    // tagged through a proxy a sync old and refused.
    shape.load("id");
    await context.sync();
    return [shape];
  } catch (err) {
    console.warn(
      `PC-IMG-REFUSED host rejected the picture insert — inserting native shapes instead. ${errorText(err)}`,
    );
    // Best-effort cleanup. Whether the rectangle survived is genuinely
    // ambiguous: this repo's fake host models a rejected sync as discarding the
    // whole batch (test/office-render.test.ts), while the partial-landed logic
    // in insertDemoDeck exists precisely because EARLIER batches do commit. Both
    // can be true — the open question is only what happens to commands queued
    // before the failing one in the SAME batch. So: try to delete, ignore the
    // outcome, and never let cleanup failure mask the fallback.
    try {
      shape?.delete();
      // The slide's listing and count ride the cleanup's own sync: "the rectangle is gone" is said only from a listing that
      // answered and is proven whole (this path costs a refused picture two reads, and a picture that works none).
      if (shape && cleanup) {
        cleanup.attempted = true;
        cleanup.listing = queueSlideShapeIds(getSlide);
        cleanup.count = queueSlideShapeCount(getSlide);
      }
      await context.sync();
    } catch {
      /* nothing landed, or the context is poisoned — either way the caller
       * draws native shapes next and a stray rect would be visible there. */
      // But whether the rectangle went is not known: it is not said to have.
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

/** One queued add per node, a big polygon split into one step per `perStep` edges (each edge is an independent shape). */
function drawSteps(
  scene: Scene,
  left: number,
  top: number,
  opts: InsertOptions,
  perStep: number,
): ((shapes: PowerPoint.ShapeCollection) => PowerPoint.Shape[])[] {
  const steps: ((shapes: PowerPoint.ShapeCollection) => PowerPoint.Shape[])[] = [];
  for (const n of scene.nodes) {
    if (n.kind === "polygon" && n.points.length > perStep) {
      for (let from = 0; from < n.points.length; from += perStep) {
        steps.push((sh) => addPolygonEdges(sh, n, left, top, from, perStep));
      }
    } else {
      steps.push((sh) => addNode(sh, n, left, top, opts));
    }
  }
  return steps;
}

/**
 * Render a scene onto a slide, committing in small batches.
 *
 * This forfeits all-or-nothing, which is a real loss: a failure now strands a
 * partial chart instead of leaving the slide clean. It buys the only thing that
 * matters more — the chart arriving at all — and it is why `created` is
 * returned even on failure, so a caller can clean up what landed.
 *
 * The batches also make progress REAL: shapes committed over shapes total is a
 * fact, not the estimate a single opaque sync would force us to invent.
 *
 * `opts.pictureBase64` short-circuits all of that: one picture, one sync, no
 * batching to do — see `wantsPicture` for when that applies and
 * `renderPictureShape` for the fall-through when the host refuses.
 */
export async function renderShapesChunked(
  context: PowerPoint.RequestContext,
  getSlide: SlideThunk,
  scene: Scene,
  opts: InsertOptions,
  onBatch?: (sending: number, total: number) => void,
  /**
   * Filled with every shape this call creates, as it creates them.
   *
   * The return value only exists if the whole render succeeded, and a render
   * that stalls half way has still COMMITTED every batch before the one that
   * died — those shapes are on the slide and the caller has no other handle on
   * them. An update that deleted the old chart first then left that partial
   * chart behind as unreachable litter, under whatever it drew next. Passing a
   * sink is how the caller gets to clean up what it started.
   */
  sink?: PowerPoint.Shape[],
): Promise<PowerPoint.Shape[]> {
  assertDrawable(scene);
  if (wantsPicture(opts, scene)) {
    // Report the picture as a single unit of work so a caller's progress bar
    // doesn't sit at zero and then jump — the picture IS the whole chart.
    onBatch?.(1, 1);
    // TIMED, because this is the other half of the picture question. An update
    // that draws a picture cannot take the in-place path — a picture is not in
    // the scene the differ compares — so it redraws, and ~29 of those happen a
    // round. Whether that is worth a feature depends on what this costs against
    // the shape-by-shape draw it replaces, and `batch issued` reports this as
    // `1 of 1` with no elapsed time at all.
    const picStartedAt = Date.now();
    const picture = await renderPictureShape(context, getSlide, scene, opts, sink);
    if (picture.length) {
      // `nodes` is what the picture stands in FOR — the comparison this exists
      // to make is against the same chart drawn shape by shape, and the node
      // count is what sets that price.
      trace("draw", "drew the chart as one picture", {
        ms: Date.now() - picStartedAt,
        nodes: scene.nodes.length,
        shapes: estimateOfficeShapes(scene),
      });
      if (sink) pushAll(sink, picture);
      return picture;
    }
    trace("draw", "the picture was refused — drawing the nodes instead", { ms: Date.now() - picStartedAt });
    // Refused: fall through and draw the nodes instead, in this same context.
  }
  // Handed a picture and drawing shapes: the pane must not say a picture went in (`wantsPicture` said why, in the console).
  if (opts.pictureBase64) notePictureRefused(true);
  const { dx: left, dy: top } = frameOrigin(opts);
  /** The most a sync may carry: ten, or what a caller asked for to go smaller (a caller's own size is also where it starts). */
  const ceiling = opts.shapesPerSync ?? SHAPES_PER_SYNC;
  /** Small first, then the time per shape the last batch measured decides (`batch-pace.ts`); a slide this run has timed starts from that. */
  let batchSize = opts.shapesPerSync ?? startBatchSize(slideKeyFor(opts, getSlide), ceiling);
  // The sink IS the accumulator when one was passed, so a throw leaves the
  // caller holding exactly what got drawn — no copying, nothing to keep in step.
  const created: PowerPoint.Shape[] = sink ?? [];
  // SHAPES, not nodes. One node is not one shape: a wedge fans out into up to 62
  // triangles and a polygon becomes one line per edge, so slicing scene.nodes by
  // batchSize handed the host ~50 shapes for a pie and 253 for a violin —
  // exactly the flood this batching exists to prevent. (Every batching test used
  // the all-rect `stacked` config, where nodes and shapes happen to be 1:1, so
  // none of them saw it.) Big polygons are split across batches too; each edge is
  // an independent shape, so there is nothing to keep together.
  // A big polygon is cut into steps of the smallest batch, so a batch shrunk to two is not handed ten edges at once.
  const steps = drawSteps(scene, left, top, opts, opts.shapesPerSync ?? MIN_BATCH);

  const total = estimateOfficeShapes(scene);
  let sent = 0;
  let s = 0;
  // Which batch this is. `created` can arrive as a non-empty sink, so its length
  // is not a batch counter.
  let batchNo = 0;
  /** The previous batch's sync duration — the number differencing could not give. */
  let prevBatchMs: number | undefined;
  /**
   * How much THIS call has banked, and where — so the sentinel's first-batch
   * shapes can be moved onto the real slide key once the host names it, without
   * moving another draw's shapes that happen to sit under the same sentinel.
   */
  let bankedHere = 0;
  let bankedUnder: string | undefined;
  /** What the final batch drew — so its `settled` line can report a size, not just a time. */
  let lastDrew = 0;
  while (s < steps.length) {
    // The stop check, and the only place it can honestly go: batches already
    // committed are on the slide and a sync in flight cannot be recalled, so
    // "stop" means "queue nothing further". Throwing here rather than returning
    // early is deliberate — every caller already has a path for a render that
    // did not finish (it sweeps what landed), and a stop leaves exactly the
    // same partial chart a stall does. Returning `created` would instead report
    // a half-drawn chart as a successful render, group it, and tag it.
    throwIfStopped();
    // Fresh slide proxy per batch: a proxy held across the previous sync may have
    // been rewritten to an unusable getItem(id) — see SlideThunk.
    // Every shape added here is remembered by its box, so a failed draw's sweep can tell the draw's
    // own shapes on the slide from a co-author's (`identifyDrawDebris`).
    const shapes = recordQueuedBoxes(getSlide().shapes);
    batchNo++;
    const before = created.length;
    // Always draw at least one step, then keep going while the batch stays under
    // budget — a single indivisible node (a 16-triangle wedge fan) is its own
    // floor, and drawing it alone is the smallest batch available.
    do {
      pushAll(created, steps[s++](shapes));
    } while (s < steps.length && created.length - before < batchSize);
    // Read each shape's id back on the batch's OWN sync — free, because the
    // sync is happening anyway, and it is what lets a later re-fetch find these
    // exact shapes again. Without ids the only way to identify a chart's shapes
    // in a fresh read is "the last N on the slide", which is true of a blank
    // slide this run added and false of the one the user is looking at.
    //
    // EVERY shape, the anchor included. Running this one shape behind — to leave
    // the anchor unresolved for the tag write — was built, shipped, and measured
    // at no effect on the host it was for; see the note beside `CHART_ORIGIN_TAG`
    // before rebuilding it.
    loadIdsOf(created.slice(before));
    // TRIED HERE AND REVERTED: writing the config tag on `created[0]` in this
    // same sync. Recorded because the reasoning behind it is sound and somebody
    // will have it again.
    //
    // The evidence for it is real. Every refused tag write in the 2026-08-07 log
    // is a proxy several batches old — `shapes.getItem("27") /* originally
    // addTextBox(...) */`, where 27 is the title box drawn in the FIRST batch and
    // written to in the LAST — and the probe answers the other half:
    // `tags-on-fresh-shape: yes`. A shape has its tags collection the moment it
    // is added; what it does not survive is the round trip that rewrites its
    // object path. So this sync looks like the one window the web host honours.
    //
    // **THE PROBE STOPPED ANSWERING THIS IN ROUND 254 — noted 2026-09-10, and
    // the first draft of this note got it backwards.** Over 429 round files
    // `tags-on-fresh-shape` reads `yes` 229 of 229 up to round 253 and `threw`
    // 192 of 200 after it, the boundary being 77f9ca4, our own commit.
    //
    // THAT IS NOT THE HOST CHANGING ITS MIND. All 192 of those `threw` carry the
    // same detail, without exception: `InvalidParam passed to GetItem(id)` —
    // the probe failing to RESOLVE ITS SLIDE, which is the round-254 stale-id
    // artifact. It never reaches the tags collection. So post-254 is a
    // NON-ANSWER, not a contrary one, and the honest statement is that this
    // question has not been asked since round 253 rather than that its answer
    // went stale. A first draft said "the probe half is stale", which tells a
    // reader the evidence now points the other way. It does not point anywhere.
    //
    // WHAT THAT COSTS THE ARGUMENT ABOVE, stated at full strength because the
    // first draft understated it. The 2026-08-07 log supports only the NEGATIVE
    // half — that a proxy several batches old gets refused. The POSITIVE half,
    // "a shape has its tags collection the moment it is added", was never
    // supported by anything but this probe answer, and that answer is now
    // 229 rounds old with nothing since. Calling the probe mere corroboration
    // was wrong: on the half that licenses this sync, it is the only evidence
    // there is. Treat the sync below as resting on a measurement that has not
    // been re-taken, not on a fact re-confirmed nightly.
    //
    // What it breaks is the case where grouping WORKS. The group is tagged as
    // well, and both tags are then findable, so the deck scan counts one chart
    // twice and an in-place update can pick the wrong one — eleven tests, and
    // among them "follows a chart the user has DRAGGED" going 277pt wrong. A
    // chart that teleports on every desktop edit is a worse bug than one that is
    // not re-editable on the web.
    //
    // The fix this wants is a SECOND key that only the recovery path reads, or
    // dropping the anchor's tag once the group's lands. Both are real changes
    // with their own guards, not a line in this loop.
    sent += created.length - before;
    const upTo = Math.min(sent, total);
    // Reported BEFORE the sync, and deliberately: the sync is where a bad host
    // stops answering, so this is the number that has to be on screen WHILE we
    // wait. Reporting after would leave the pane naming the previous phase and
    // blaming the wrong one for the stall.
    onBatch?.(upTo, total);
    // The idle gap, on the FIRST batch only — the baseline the stall record has
    // no meaning without. Every draw stall on record is a first batch, and the
    // first one to name its predecessor said `rasterising a slide, idleMs: 1`.
    // Whether either number is remarkable depends entirely on what the batches
    // that SURVIVE report.
    //
    // `idleMs` got its baseline first and DIED of it — survivors span 1ms to
    // 2182ms, two of them at exactly 1ms, so the gap separates nothing. The
    // predecessor's NAME was then left in the same condition for two more
    // rounds: recorded on stalls, never on successes. Round 9 made that
    // untenable by producing two stalls naming two DIFFERENT calls (`selecting
    // a shape` and `rasterising a slide`) while thirteen draws in the same round
    // survived and said nothing about what they followed.
    //
    // So both halves are recorded here, together, and one round decides whether
    // the identity of the preceding call discriminates or goes the way the gap
    // did. First batch only: a later batch's predecessor is always the batch
    // before it, which says nothing and would cost three lines a chart.
    //
    // ISSUED, not committed — and the name is load-bearing. This line was called
    // `batch committed` for as long as it existed, while being written one
    // statement BEFORE the sync it describes, so every stall on record left a
    // line claiming the batch it killed had committed. Two hand analyses of the
    // same data died on it: one paired the lines with draws and reported 0
    // stalls in 32, the other counted them as successes and manufactured a 6x
    // rasterise effect that was not there. Both are written up in
    // `scripts/triage.mjs`, which compensates by ignoring this message entirely
    // and reading `gave up waiting` instead. A comment in the reader is not the
    // fix; a truthful name in the writer is. The commit has no line of its own
    // on purpose — the next batch's `issued` implies it, and the last one's is
    // the draw returning.
    // What this run had already put on THIS slide before the batch, and how long
    // the previous batch took. Both recorded on every batch, stalled or not,
    // because a value written down only when something goes wrong cannot be
    // compared against anything — the mistake this file has now made four times.
    //
    // `onSlide` is the input to the quadratic per-slide cost and has never been
    // recorded; `prevBatchMs` is the batch duration, which until now had to be
    // differenced out of consecutive `issued` timestamps and so silently
    // included every bit of inter-batch work.
    // Keyed on the slide when the caller named one, and on a sentinel when it
    // did not — because `opts.slideId` is absent on most draws and this field
    // was populated on SEVEN of forty-six batches in its first real round. A
    // number that is missing five times out of six cannot answer the question
    // it was added for, which is the cost curve's own input.
    //
    // `(visible)` is honest rather than convenient: an unnamed target is the
    // slide the user is looking at, which is exactly where the repeated-draw
    // case lives (editing a chart in place redraws every shape onto it). The
    // key is emitted beside the count, so a reader can see when a total is
    // accumulating across what may be more than one slide instead of having to
    // assume it is not.
    //
    // That escape hatch earned its keep immediately, and then had to be closed.
    // The round of `4feb5be` redrew eight charts on eight DIFFERENT slides
    // through `updateChartsInSlides`, which never filled `slideId` in, so every
    // one of them keyed on `(visible)` and the counter climbed to 260 — a
    // number that describes no slide in the deck. `onSlideKey` said so on every
    // line, which is the only reason it was caught rather than plotted; the
    // update path names the slide now (`it.target.slideId`), so the counter is
    // per-slide there as it always claimed to be.
    //
    // …and the INSERT path was still on the sentinel, which is worse than
    // untidy. `slideHoldsOnlyChart` reads this counter to decide whether an
    // empty read of a slide is believable, and it authorises deleting the
    // user's slide. A chart inserted the ordinary way — the pane's Insert
    // button, no id — banked its twenty-four shapes under `(visible)`, so
    // `shapesDrawnOn(realId)` answered ZERO for a slide this run had just
    // filled, and the guard would have believed the host's empty read on
    // exactly the slide it was written to refuse. Round `393e6e4` is where that
    // showed: every batch of `insert onto a slide that already has content`
    // keyed on the sentinel while every other scenario named its slide.
    //
    // The id is free. `insertSceneIntoSlide` already queues `slide.load("id")`
    // before the first batch, so from the second batch on the host has answered
    // it — `slideKeyFor` reads it through `loadedValue`, because a caller that
    // did not queue the load throws `PropertyNotLoaded` on the property access
    // rather than returning undefined. The first batch is retagged rather than
    // lost: its shapes are moved onto the real key the moment one is known, so
    // the total is right even though the first line is written before the host
    // could say.
    const slideKey = slideKeyFor(opts, getSlide);
    if (bankedUnder !== undefined && bankedUnder !== slideKey && bankedHere > 0) {
      // Only this call's own shapes move. The sentinel is shared, so taking its
      // whole total would steal another draw's count.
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
    // Budget per BATCH, not per chart: a stalled host must still be caught, but
    // the limit now measures a batch we know the host can swallow.
    try {
      await withTimeout(
        settleBatch(context.sync(), created.slice(before)),
        BATCH_TIMEOUT_MS,
        `drawing shapes ${upTo - (created.length - before) + 1}-${upTo} of ${total}`,
      );
    } catch (err) {
      // The deadline is ours, not the host's: the sync inside it has not answered, and may still land. Said here, where the timeout is
      // raised, because `settleBatch` only sees what the sync itself says (2026-12-23: ten shapes landed after a given-up batch and none
      // was proven the draw's).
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
  // THE LAST BATCH OF EVERY DRAW WAS NEVER TIMED, and the gap is not random.
  //
  // `prevBatchMs` is only ever read by the NEXT batch's `issued` line, so a
  // draw's final batch went unrecorded — 4,583 of 8,771 batches across the
  // archive, measured 2026-09-05 — and a chart small enough to fit in ONE batch
  // was never timed at all. The sizes this project draws are 7, 9, 10, 11, 14,
  // 16, 24 and 103 shapes, and all 1,799 draws at 7, 9 or 10 were silent.
  // `estimateInsertMs` prices exactly those, so its curve was fitted on a
  // sample containing none of them; see `src/core/insert-cost.ts`.
  //
  // Its own message rather than a field on `batch issued`, so every reader of
  // that line keeps the shape it has always had.
  //
  // `onSlideAfter` IS AFTER, and the name says so because the sibling field on
  // `batch issued` is before. Not restated as a "before" here: on a
  // single-batch draw the count is still banked under the `(visible)` sentinel
  // — the retag only runs when a LATER batch arrives — so a before-value would
  // be the fabricated zero that made the first reading of this data wrong by
  // 13x. `drew` is emitted instead, and a reader who wants the before can
  // subtract it and check `onSlideKey` first.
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
