/**
 * Updating a drawn chart in place instead of redrawing it.
 */
import { STOP_GRACE_MS } from "./host-timing";
import { withStopGrace } from "./run-stop";
import type { Scene } from "../core/scene";
import { clampDim } from "../core/chart";
import type { ChartConfig } from "../core/types";
import {
  checkShapesAgainstScene,
  fullWritePlan,
  liveScaleOfScene,
  titleScaleOfScene,
  planSceneUpdate,
  sceneFingerprint,
  sceneInkOffset,
  sizesOfAHalfWrite,
  type SceneUpdatePlan,
  type ShapeMismatch,
} from "../core/scene-diff";
import { trace } from "../core/trace";
import { isConfirmedMember, isLive, loadedValue, tagValue } from "./office-proxy-read";
import { errorText } from "./office-error-text";
import type { EditTarget, InsertOptions } from "./render-types";
import { buildStoredScene } from "./scene-limit";
import {
  groupScaleIfMembersSilent,
  hostEvidence,
  liveBox,
  type SeenOnTheSlide,
  type WriteStarted,
} from "./shape-evidence";
import { spotOf, withSpotFirst } from "./begun-frame";
import { boundedSync } from "./host-deadline";
import { syncsOf } from "./host-run";
import { groupMembersInOrder } from "./group-members";
import { cornerAfterEdit, frameOrigin } from "./frame-origin";
import { CHART_ORIGIN_TAG, CHART_SCENE_TAG, CHART_TAG, configTagValue, isGroupShape } from "./chart-tags";
import { begunTag, fingerprintIn, isBegun } from "./scene-tags";
import { nodeNameOf } from "./part-evidence";
import { shapeIsPicture } from "./parts-list-kept";
import { applyAltText, applyNodeInPlace } from "./shape-draw";
import { canRotate } from "./host-support";
import { nextBatchSize, noteShapeMs, startBatchSize } from "./batch-pace";

/**
 * How many shapes an in-place update writes before it syncs. Six is under the largest write this host has been measured to take
 * (nine shapes per chart completed 13 of 13; eighteen crashed PowerPoint six times) and low enough to bite on the charts that need
 * it. A host-pacing number like `RASTER_GAP_MS`: the smallest step observed to work, to move only when a round says so.
 */
const IN_PLACE_WRITES_PER_SYNC = 6;

/**
 * The smallest chart a redraw will adopt from a resize: the pane's own minimum
 * for its Width and Height fields (`syncSizeFromInputs` in `pane-chrome.ts`). A hand
 * resize below it is a thumbnail the layout has nothing sensible to draw in, and
 * the redraw keeps the config's size as before.
 */
const KEPT_MIN_WIDTH = 80;
const KEPT_MIN_HEIGHT = 60;

/** A hand-given size in tenths of a point (what the host reads back), or null where it is too small to lay a chart out in. */
export function keptSize(width: number, height: number): { width: number; height: number } | null {
  if (width < KEPT_MIN_WIDTH || height < KEPT_MIN_HEIGHT) return null;
  return { width: Math.round(width * 10) / 10, height: Math.round(height * 10) / 10 };
}

/**
 * The size the person's stretch makes of the scene that was drawn, or null where it is too small to lay a chart out in. One
 * answer for the redraw that keeps it and for the paths that only read it (`atSlideSize`).
 */
export function resizedSize(prev: Scene, scale: { x: number; y: number }): { width: number; height: number } | null {
  // Tenths of a point: the host reads sizes back to about that.
  const fit = (side: number, factor: number) =>
    factor === 1 ? side : clampDim(Math.round(side * factor * 10) / 10, side);
  const size = { width: fit(prev.width, scale.x), height: fit(prev.height, scale.y) };
  return keptSize(size.width, size.height) && size;
}

/**
 * The redraw that keeps the person's size. `tryInPlaceUpdate` declines to write geometry onto a chart the person has resized, and a
 * redraw at the config's size would snap it back to the size it was DRAWN at; an edit after a resize keeps the resize, so the redraw
 * is built at the size the shapes had.
 *
 * `scale` is the factor the person stretched the rects by, and every member scales by the same one, so it is also the factor for the
 * config's frame: the chart is laid out afresh at `width * x` by `height * y`. The group's box lands within a few points of the
 * person's, not on it (the ink margin does not scale), and fonts keep their size, as when PowerPoint resizes a group. Nothing is read
 * from the host here.
 *
 * The adopted size is written into the config tag: the next update rebuilds the scene from the stored config and checks it against the
 * stored fingerprint before it trusts the shapes, so a redraw at the person's size that left the old width in the tag would decline
 * the in-place path for good.
 *
 * Only taken when the caller has not asked for another. A scene whose canvas is not the stored one's was built at a size somebody
 * chose (the pane's Width field), and a scene its own config does not build would be replaced by one it never made, since this
 * rebuilds from `tagData`. Both, and a picture update (its raster would be stretched), mean `null`: draw what you were given. The
 * caller learns the size through `EditTarget.size`.
 */
export function keepResizedSize(
  it: { scene: Scene; target: EditTarget; opts?: InsertOptions },
  seen: SeenOnTheSlide,
): { it: typeof it; size: { width: number; height: number } } | null {
  const { prev, scale } = seen;
  const tagData = it.opts?.tagData;
  if (!prev || !scale || !tagData || it.opts?.pictureBase64) return null;
  if (it.scene.width !== prev.width || it.scene.height !== prev.height) return null;
  try {
    const asked = JSON.parse(tagData) as ChartConfig;
    if (sceneFingerprint(buildStoredScene(asked)) !== sceneFingerprint(it.scene)) return null;
    const size = resizedSize(prev, scale);
    if (!size) return null;
    const kept = { ...asked, ...size };
    trace("draw", "redrawing at the size the user gave the chart", {
      drawn: [prev.width, prev.height],
      kept: [size.width, size.height],
      scale: { x: scale.x, y: scale.y },
      samples: scale.samples,
      // Whose size it was: the members' (what `samples` counts) or, for a host
      // whose members said nothing about size, the group's own box.
      via: scale.via ?? "members",
    });
    return { it: { ...it, scene: buildStoredScene(kept), opts: { ...it.opts, tagData: JSON.stringify(kept) } }, size };
  } catch {
    return null;
  }
}

/**
 * A chart's shapes as an in-place update maps them, off what the resolve read: the tagged shape and `shapes[n]` drawing node `n` (the
 * group's members in order for a grouped chart, whose first member is node 0 and whose group is the tagged shape). Undefined when the
 * resolve left no way to map them.
 */
export function chartShapesOf(entry: {
  old: PowerPoint.Shape;
  parts: PowerPoint.Shape[];
  groupMembers: PowerPoint.ShapeScopedCollection | undefined;
}): { old: PowerPoint.Shape; shapes: PowerPoint.Shape[] } | undefined {
  let anchor: PowerPoint.Shape | undefined;
  let parts = entry.parts;
  if (!parts.length) {
    const members = groupMembersInOrder(entry.groupMembers);
    if (members.length) [anchor, ...parts] = members;
  }
  return parts.length ? { old: entry.old, shapes: [anchor ?? entry.old, ...parts] } : undefined;
}

/** A bounded sync, its milliseconds pushed onto `into`: the in-place update's `syncMs`. */
async function timedSync(context: PowerPoint.RequestContext, what: string, into: number[]): Promise<void> {
  const at = Date.now();
  // A host that never answers would hold a Stop for the whole deadline.
  await withStopGrace(boundedSync(context, what), STOP_GRACE_MS);
  into.push(Date.now() - at);
}

/**
 * The plan that rewrites EVERY shape, when what the shapes read is what a half-written chart looks like and not a person's resize. An
 * update that stopped part-way (a sync the host never answered) leaves some shapes at the new scene's size and the rest at the stored
 * one's, which the next update would read as a resize, redraw and stall again. `sizesOfAHalfWrite` tells the two apart; the repair is
 * the full rewrite of every property of every node. Undefined for everything else, which is declined as before.
 */
function halfWrittenPlan(
  prev: Scene,
  next: Scene,
  live: { name?: string; width?: number; height?: number }[],
  at: { plan: SceneUpdatePlan; read: { off: ShapeMismatch | null } },
): SceneUpdatePlan | undefined {
  if (at.read.off?.what === "name") return undefined;
  // A write that touches no geometry never asked the sizes: ask them here, for this one question.
  const sized = at.plan.parts.some((p) => p.includes("box"))
    ? at.read
    : checkShapesAgainstScene(prev, live, { sizes: true });
  if (sized.off?.what !== "size") return undefined;
  const verdict = sizesOfAHalfWrite(prev, live);
  if (!verdict.half) {
    // Said, because the redraw's own line says "resized" too and not which test refused.
    trace("draw", "not healing the chart in place: its sizes read as a resize, not a half write", { why: verdict.why });
    return undefined;
  }
  const full = fullWritePlan(prev, next, canRotate());
  if (!full) trace("draw", "not healing the chart in place: a node of it cannot be written in place", {});
  return full ?? undefined;
}

/**
 * The writes of an in-place update: the changed shapes in chunks of at most `IN_PLACE_WRITES_PER_SYNC` (the first a small one, then
 * the size the last sync's time allows), then the tags, then (when the corner may have moved) the origin tag. Throws what a failing
 * sync throws; answers the target the chart now has, or "unreadable" when the host would not say where the corner went (everything
 * was written by then).
 *
 * Not atomic: a chunk that throws leaves the chart half updated, and a host that never answers a sync has often still run it. The
 * redraw that follows is draw-first and leaves the old chart alone when it fails, so the chart may be neither scene. The caller marks
 * `seen.writing` BEFORE the first write, and `half-write.ts` reads the shapes back to say which scene they are at.
 *
 * In chunks because what this host refuses is size, not share (measured: eighteen shapes per chart crashed PowerPoint six times, nine
 * completed). The tags ride the last chunk when nothing is read back after them (the corner cannot have moved), one sync fewer per
 * retitle or recolour; that leans on the host running a batch's commands in order.
 */
async function writeInPlace(
  context: PowerPoint.RequestContext,
  w: WriteStarted,
  chart: { old: PowerPoint.Shape; shapes: PowerPoint.Shape[] },
  run: { syncs: number; ms: number[] },
): Promise<EditTarget | "unreadable"> {
  const { it, plan, dx, dy, opts, cornerMayMove } = w;
  const { old, shapes } = chart;
  const tagData = it.opts?.tagData ?? "";
  let landed: EditTarget = it.target;
  const tagsRideLast = !cornerMayMove && plan.changed.length > 0;
  const drawn = sceneFingerprint(it.scene);
  const queueTags = () => {
    old.tags.add(CHART_TAG, tagData);
    old.tags.add(CHART_SCENE_TAG, w.marksCorner ? begunTag(drawn, w.spot) : drawn);
    const o = it.target.origin;
    if (o?.unwritten) old.tags.add(CHART_ORIGIN_TAG, JSON.stringify([o.left, o.top, o.anchorLeft, o.anchorTop]));
    applyAltText(old, opts);
  };
  // Small first, then what the last sync measured decides (`batch-pace.ts`), never over `IN_PLACE_WRITES_PER_SYNC`. A write is a
  // fact of its slide: its own key, apart from the draws', whose shapes cost more to add than these cost to change.
  const paceKey = it.target.slideId ? `write:${it.target.slideId}` : undefined;
  let chunk = startBatchSize(paceKey, IN_PLACE_WRITES_PER_SYNC);
  // Marked with the first shapes, unless they and the tags are one sync: a write that ends part-way may leave nobody who knows of it, and
  // the next update then rewrites every shape (`planInPlaceWrite`).
  if (w.was.scene && !(tagsRideLast && chunk >= plan.changed.length)) {
    old.tags.add(CHART_SCENE_TAG, begunTag(w.was.scene, w.spot));
    markFrame(w, old);
  }
  for (let i = 0; i < plan.changed.length;) {
    const upTo = Math.min(i + chunk, plan.changed.length);
    for (let k = i; k < upTo; k++)
      applyNodeInPlace(shapes[plan.changed[k]], it.scene.nodes[plan.changed[k]], dx, dy, opts, plan.parts[k]);
    if (tagsRideLast && upTo >= plan.changed.length) queueTags();
    run.syncs++;
    await timedSync(context, "updating the shapes a chart actually changed", run.ms);
    const ms = run.ms[run.ms.length - 1];
    noteShapeMs(paceKey, upTo - i, ms);
    chunk = nextBatchSize(chunk, upTo - i, ms, IN_PLACE_WRITES_PER_SYNC);
    i = upTo;
  }
  // The tags LAST: after the shapes they describe, in their own sync, or queued behind the last chunk's writes. They are what makes
  // the chart re-editable, so committing them before those shapes would leave a chart whose config claims an edit its shapes have not
  // taken. The alt text is part of what the edit changed (`Scene.title` and `desc` are not nodes, so the differ cannot say so).
  if (!tagsRideLast) queueTags();
  // Read in THIS sync, which runs after every geometry write has committed, so the group's box is the one the edit left.
  if (cornerMayMove) old.load("left,top");
  if (!tagsRideLast) {
    run.syncs++;
    await timedSync(context, "writing the chart's tags after an in-place update", run.ms);
  }
  if (!cornerMayMove) return landed;
  const moved = cornerAfterEdit(it.target, old, dx, dy, w.healing);
  if (moved === "unreadable") return "unreadable";
  if (moved || w.marksCorner) {
    // Only when the corner really moved: its own sync, after the config and fingerprint, for the reason they are after the shapes.
    if (moved) old.tags.add(CHART_ORIGIN_TAG, JSON.stringify([dx, dy, moved.left, moved.top]));
    if (w.marksCorner) old.tags.add(CHART_SCENE_TAG, drawn);
    run.syncs++;
    await timedSync(context, "writing the chart's origin tag after an in-place update", run.ms);
    if (moved) landed = moved;
  }
  return landed;
}

/**
 * The frame a write draws at, on record with its mark where it is not the one there: a chart that is resized after a write stopped on it
 * has nothing else to go by (`withStandingFrame`).
 */
function markFrame(w: WriteStarted, old: PowerPoint.Shape): void {
  const o = w.it.target.origin;
  const [left, top] = [loadedValue(() => old.left), loadedValue(() => old.top)];
  if (!o || !w.cornerMayMove || left === undefined || top === undefined) return;
  if (w.healing || Math.abs(left - o.anchorLeft) > 0.01 || Math.abs(top - o.anchorTop) > 0.01)
    old.tags.add(CHART_ORIGIN_TAG, JSON.stringify([w.dx, w.dy, left, top]));
}

/** `tryInPlaceUpdate`'s way of declining: traces why and answers false. */
type Decline = (why: string, extra?: Record<string, unknown>) => false;

/**
 * THE SHAPES THE SCENE'S NODES ARE WRITTEN TO: the anchor (when the chart is a group) and the parts after it, or false once `no` has
 * said why the chart has none.
 */
function findShapesForNodes(
  entry: {
    it: { scene: Scene; target: EditTarget };
    parts: PowerPoint.Shape[];
    listedParts?: (PowerPoint.Shape | undefined)[];
    groupMembers?: PowerPoint.ShapeScopedCollection;
  },
  no: Decline,
): { anchor: PowerPoint.Shape | undefined; parts: PowerPoint.Shape[] } | false {
  const { it, groupMembers } = entry;
  // A part the host refused by its id is read off the slide's own list: not to be written (`isLive`), but it says its size.
  let parts = entry.parts.map((p, k) => (isLive(p) ? p : (entry.listedParts?.[k] ?? p)));
  // No parts tag is not no parts: a grouped chart never gets one, its shapes live inside the group, so they are read off the group.
  // The one-for-one check later is what makes this safe.
  // The anchor comes with them: for a parts-list chart the tagged shape IS node 0, for a grouped chart it is the GROUP and node 0 is
  // the group's first member (using the group as node 0 wrote the anchor's properties onto the group itself).
  let anchor: PowerPoint.Shape | undefined;
  if (!parts.length) {
    const members = groupMembersInOrder(groupMembers);
    if (members.length) [anchor, ...parts] = members;
  }
  if (!parts.length)
    return no("the chart has no parts list and no readable group members, so its nodes cannot be mapped to shapes", {
      // What was observed, not only what was concluded: `groupMembersInOrder` returns `[]` for three reasons told apart here. No
      // member collection was queued (`absent`: the chart was not read as grouped), the host would not load its items
      // (`members: null`), or it held fewer than two (`members: 0` or `1`).
      collection: groupMembers ? "queued" : "absent",
      members: groupMembers ? (loadedValue(() => groupMembers.items)?.length ?? null) : null,
      nodes: it.scene.nodes.length,
      slideId: it.target.slideId,
      shapeId: it.target.shapeId,
    });
  return { anchor, parts };
}

/**
 * THE STORED SCENE: the chart's config tag rebuilt and held against its scene fingerprint and its shapes. The scene the config
 * drew, and the fingerprint that was stored, or false once `no` has said why this chart's shapes cannot be trusted to be that scene.
 */
function checkStoredScene(
  config: string,
  sceneTag: string | undefined,
  parts: PowerPoint.Shape[],
  no: Decline,
): { prev: Scene; scene: string; begun: boolean } | false {
  // States the CONDITION, not a story about how it arose: a refusal cannot know why the tag is missing.
  if (!sceneTag) return no("the chart carries no scene fingerprint to compare against");
  let prev: Scene;
  try {
    prev = buildStoredScene(JSON.parse(config) as ChartConfig);
  } catch {
    return no("the stored config will not parse");
  }
  // The shapes have to line up with the nodes ONE FOR ONE: the anchor is node 0 and the parts tag lists the rest in drawing order.
  // A short parts tag has no usable mapping.
  if (prev.nodes.length !== parts.length + 1)
    return no("the parts list does not match the scene one for one", {
      parts: parts.length + 1,
      nodes: prev.nodes.length,
    });
  const scene = fingerprintIn(sceneTag);
  if (sceneFingerprint(prev) !== scene) return no("the stored config no longer renders to the scene that was drawn");
  return { prev, scene, begun: isBegun(sceneTag) };
}

/**
 * THE RESIZE OF A CHART WHOSE SCENE IS NOT VOUCHED FOR: made by the skill (no fingerprint), drawn by an earlier build, or with a
 * part deleted by hand. It is redrawn, and the redraw has to keep the person's size (`keepResizedSize`). Shapes are paired by name,
 * as their number may differ, and the bars' own factor is not enough: an engine that draws the bars on another axis makes them all
 * taller by one factor too. A person's resize stretches the texts' boxes with them, so every text has to say it as well. Where an earlier build laid the chart out another way no one
 * factor fits, and the title says it (`titleScaleOfScene`).
 * A chart a write left part-way (`begun`) has two scenes' sizes, so only the corner a deleted part held open is read off it.
 */
function measureUnvouched(
  config: string,
  origin: EditTarget["origin"],
  shapes: PowerPoint.Shape[],
  seen: SeenOnTheSlide,
  begun: boolean,
): void {
  let prev: Scene;
  try {
    prev = buildStoredScene(JSON.parse(config) as ChartConfig);
  } catch {
    return;
  }
  const named = new Map<string, PowerPoint.Shape | null>();
  const drawnFor = new Set<string>();
  for (const s of shapes) {
    const name = loadedValue(() => s.name);
    // Two shapes of one name are neither.
    if (name) named.set(name, named.has(name) ? null : s);
    if (name) drawnFor.add(name).add(nodeNameOf(name));
  }
  const live = prev.nodes.map((n) => {
    const s = n.name ? named.get(n.name) : undefined;
    return s ? { name: n.name, width: loadedValue(() => s.width), height: loadedValue(() => s.height) } : {};
  });
  const scale = begun ? undefined : (liveScaleOfScene(prev, live, true) ?? titleScaleOfScene(prev, live) ?? undefined);
  // The corner of what is still in the group: a title deleted by hand no longer holds it open.
  const there = { ...prev, nodes: prev.nodes.filter((n) => !n.name || drawnFor.has(n.name)) };
  const [was, is] = [sceneInkOffset(prev, canRotate()), sceneInkOffset(there, canRotate())];
  // Only where the group began as this scene does: a part an earlier build never drew is not one that was deleted.
  const began = (at: number, corner: number) => Math.abs(at - corner) < 0.5;
  if (
    origin &&
    was &&
    is &&
    began(origin.anchorLeft - origin.left, was.x) &&
    began(origin.anchorTop - origin.top, was.y)
  ) {
    const by = scale ?? { x: 1, y: 1 };
    seen.cornerLost = { x: (is.x - was.x) * by.x, y: (is.y - was.y) * by.y };
  }
  if (!scale) return;
  seen.prev = prev;
  seen.scale = scale;
}

/**
 * The resize of a chart that is one shape to the reader: a picture that is drawn as shapes now (Explode, or a picture chart whose
 * tick was cleared), or a group whose members the host would not list (`groupScaleIfMembersSilent`). A picture is the chart's whole
 * frame, so its box says the size; a group's box says it only of the very scene that was drawn.
 */
function measureWhole(tags: { config: string; scene?: string }, old: PowerPoint.Shape, seen: SeenOnTheSlide): void {
  const { width, height } = liveBox(old);
  if (!width || !height) return;
  let prev: Scene;
  try {
    prev = buildStoredScene(JSON.parse(tags.config) as ChartConfig);
  } catch {
    return;
  }
  if (shapeIsPicture(old) !== true) {
    // The anchor of an ungrouped chart is one of its shapes, and its box says nothing of the chart's.
    if (!isGroupShape(old)) return;
    const scale = sceneFingerprint(prev) === tags.scene && groupScaleIfMembersSilent(prev, old, []);
    if (scale) Object.assign(seen, { prev, scale });
    return;
  }
  const factor = (live: number, drawn: number) => (Math.abs(live - drawn) < 1 ? 1 : live / drawn);
  const [x, y] = [factor(width, prev.width), factor(height, prev.height)];
  if (x === 1 && y === 1) return;
  seen.prev = prev;
  seen.scale = { x, y, samples: 1 };
}

/** What the planning step decided: the shapes in node order, which of them to write, whether that heals a half write, and what was read. */
interface InPlacePlan {
  shapes: PowerPoint.Shape[];
  plan: SceneUpdatePlan;
  healed: boolean;
  read: ReturnType<typeof checkShapesAgainstScene>;
}

/**
 * How far the person has stretched a chart whose scene is vouched for, noted on `seen`: off the shapes' own sizes, or off the
 * group's box for a host whose members said nothing about size (`groupScaleIfMembersSilent`). A chart a write left part-way has
 * sizes of two scenes, which say nothing of the person.
 */
function measureShapes(
  prev: Scene,
  begun: boolean,
  group: PowerPoint.Shape | undefined,
  shapes: PowerPoint.Shape[],
  seen: SeenOnTheSlide,
) {
  const liveShapes = shapes.map((s) => ({
    name: loadedValue(() => s.name),
    width: loadedValue(() => s.width),
    height: loadedValue(() => s.height),
  }));
  seen.prev = prev;
  seen.host = hostEvidence(prev, group, shapes);
  // The group's own box, only for a host whose members said nothing about size. The tagged shape is the group exactly when
  // `anchor` came out of it.
  const byGroup = begun ? null : groupScaleIfMembersSilent(prev, group, liveShapes);
  seen.scale = begun ? undefined : (liveScaleOfScene(prev, liveShapes) ?? byGroup ?? undefined);
  return { liveShapes, byGroup };
}

/**
 * PLANNING: which shapes the edit has to write and whether the shapes on the slide are in a state to be written at all (the
 * share, heal and resize decisions). Sets `seen.prev`, `seen.host` and `seen.scale` as it reads the shapes; false once `no` has said
 * why the chart is redrawn instead.
 */
function planInPlaceWrite(
  it: { scene: Scene },
  old: PowerPoint.Shape,
  anchor: PowerPoint.Shape | undefined,
  parts: PowerPoint.Shape[],
  { prev, begun }: { prev: Scene; begun: boolean },
  seen: SeenOnTheSlide,
  no: Decline,
): InPlacePlan | false {
  // `anchor` for a grouped chart, `old` for a parts-list chart, where the tagged shape IS node 0. Getting this wrong writes node 0
  // onto the wrong object without refusing, so it is chosen once, here.
  const anchorShape = anchor ?? old;
  const shapes = [anchorShape, ...parts];
  const { liveShapes, byGroup } = measureShapes(prev, begun, anchor ? old : undefined, shapes, seen);
  const planned = (begun ? fullWritePlan : planSceneUpdate)(prev, it.scene, canRotate());
  if (!planned) return no("the two scenes are not node-compatible");
  let plan: SceneUpdatePlan = planned;
  // No share limit: any node-compatible change is written in place. Measured on the real host: 34 of 40 shapes in seven syncs of at
  // most six took 37 to 40 s and finished 4 of 4, while the redraw of the same edit took 87 to 133 s and failed or swapped the slide
  // 2 of 4 times. What kept the host up was the size of one sync (`IN_PLACE_WRITES_PER_SYNC`), not the share.
  if (!it.scene.nodes.length) return no("the chart has no parts to write");
  // Only shapes the host CONFIRMED (`isLive` is the delete path's test): writing to a shape the host would not answer for is how an
  // update edits something that is not ours. A grouped chart's shapes ALL came out of the group's collection, so they are confirmed by
  // having an id; an id-resolved parts list by not being a null object (that test on a collection item refuses every write to a
  // grouped chart).
  const confirmed = anchor ? isConfirmedMember : isLive;
  if (plan.changed.some((n) => !confirmed(shapes[n])))
    return no("the host would not confirm every shape that had to change", { changed: plan.changed.length });
  // What is actually on the slide, asked of the shapes: the scenes and tags vouch for nothing a person can change by hand (a child
  // brought to the front, a bar renamed in the Selection Pane, a corner drag). `writesGeometry` because a resize only damages a shape
  // whose geometry is written: after a retitle or recolour a stretched chart stays consistently stretched, and redrawing would throw
  // the resize away.
  const writesGeometry = plan.parts.some((p) => p.includes("box"));
  const read = checkShapesAgainstScene(prev, liveShapes, { sizes: writesGeometry });
  // A CHART AN EARLIER UPDATE LEFT HALF WRITTEN is not a chart somebody resized: it is rewritten whole, in place (`halfWrittenPlan`).
  const healed = halfWrittenPlan(prev, it.scene, liveShapes, { plan, read });
  if (healed) plan = healed;
  if (healed || (begun && read.off?.what !== "name")) {
    trace(
      "draw",
      "the chart's shapes are part-way between two scenes, as a stopped update leaves them — rewriting every shape",
      {
        nodes: plan.changed.length,
        host: seen.host,
      },
    );
  } else if (read.off)
    return no(
      read.off.what === "name"
        ? "a shape carries another node's name, so the group was reordered and its order no longer maps to the scene"
        : "the chart was resized since it was drawn, so writing its changed shapes at the stored config's size would mix two scales",
      { at: read.off.index, node: read.off.node, expected: read.off.expected, found: read.off.found },
    );
  if (byGroup && writesGeometry)
    return no(
      "the chart was resized since it was drawn — its members did not say how big they are, so the group's own box did, and writing its changed shapes at the stored config's size would mix two scales",
      { scale: { x: byGroup.x, y: byGroup.y } },
    );
  return { shapes, plan, healed: !!healed || begun, read };
}

/** What the write step needs of the call it belongs to. */
interface InPlaceCall {
  context: PowerPoint.RequestContext;
  it: { scene: Scene; target: EditTarget; opts?: InsertOptions };
  old: PowerPoint.Shape;
  opts: InsertOptions;
  seen: SeenOnTheSlide;
  no: Decline;
  run: { syncs: number; ms: number[] };
  syncMs: number[];
  syncsAtStart: number;
  startedAt: number;
}

/**
 * WRITING: marks the chart as possibly part-way between two scenes, writes it (`writeInPlace`), and says what it cost. The target the
 * chart now has, or false when the write threw or the host would not say where the corner went.
 */
async function writeInPlaceAndReport(
  call: InPlaceCall,
  anchor: PowerPoint.Shape | undefined,
  planned: InPlacePlan,
  stored: { prev: Scene; scene: string },
  config: string,
): Promise<EditTarget | false> {
  const { context, it, old, opts, seen, no, run, syncMs, syncsAtStart, startedAt } = call;
  const { shapes, healed, read } = planned;
  const plan = withSpotFirst(planned.plan, it.scene);
  const { prev, scene: sceneTag } = stored;
  const { dx, dy } = frameOrigin(opts);
  // Whether this edit can have moved the corner the origin tag is measured from.
  // That corner is the tagged shape's own left/top: the GROUP's for a grouped
  // chart, which is the bounding box of its members, and node 0's otherwise.
  const cornerMayMove =
    !!it.target.origin &&
    (anchor
      ? plan.parts.some((p) => p.includes("box"))
      : plan.changed.some((n, k) => n === 0 && plan.parts[k].includes("box")));
  // The corner of the tagged shape in each scene: of all of them for a group, of node 0 otherwise.
  const corner = (s: Scene) => sceneInkOffset(anchor ? s : { ...s, nodes: s.nodes.slice(0, 1) }, canRotate());
  const [from, to] = [corner(prev), corner(it.scene)];
  // FROM HERE THE CHART MAY BE PART-WAY BETWEEN TWO SCENES, whatever this function then answers. Set before the first write is queued:
  // a batch the host runs and never answers has still run. `half-write.ts` reads the shapes and says which scene they are at.
  const writing: WriteStarted = {
    it,
    prev,
    plan,
    dx,
    dy,
    opts,
    was: { config, scene: sceneTag },
    healing: !!healed,
    cornerMayMove,
    spot: plan.parts[0]?.includes("box") ? spotOf(it.scene, plan.changed[0]) : undefined,
    marksCorner: cornerMayMove && (!!healed || from?.x !== to?.x || from?.y !== to?.y),
  };
  seen.writing = writing;
  let landed: EditTarget;
  try {
    const wrote = await writeInPlace(context, writing, { old, shapes }, run);
    if (wrote === "unreadable")
      return no(
        "the host would not say where the chart's corner is after the edit, so its origin tag cannot be kept true",
      );
    landed = wrote;
  } catch (err) {
    writing.failure = err;
    // The message is the one every trace reader and test looks for; what is new is the field: the write may have run on the slide
    // whatever it answered, so the caller reads the shapes (`half-write.ts`) before it says anything of the old chart.
    trace("draw", "in-place update refused — redrawing instead", {
      mayBeHalfWritten: true,
      changed: plan.changed.length,
      of: it.scene.nodes.length,
      error: errorText(err),
      host: seen.host,
    });
    return false;
  }
  // `changed` of `of` is the measurement; no computed "saving" is printed (writing one node emits about twenty host statements, so any
  // per-call cost model was wrong).
  // `syncs` here is THIS chart's syncs, and `syncs` on the deck-scan lines is the round's running total: one key, two quantities, so a
  // query on it must scope to the message. Not renamed, because archived rounds carry it.
  trace("draw", "updated only the shapes that changed", {
    changed: plan.changed.length,
    of: it.scene.nodes.length,
    // The elapsed time of the whole update.
    ms: Date.now() - startedAt,
    // The slide, so a first-chart excess can be told from a slide that holds more shapes (a chart on a slide holding more shapes costs
    // more to touch, measured elsewhere at 4.7x).
    slideId: it.target.slideId,
    // How many syncs THIS update issued, counted beside the calls themselves (`run.syncs`).
    syncs: run.syncs,
    // How many syncs the shared context had already spent before this chart (`updateChartsInSlides` holds one context across all its
    // charts).
    contextSyncs: syncsAtStart,
    // In order. The last one carries the tags (the config's, or the origin tag's when the corner moved; with `tagsRideLast` it is the
    // last shape chunk), and the ones before it are the shape writes.
    syncMs,
    // What the shapes were asked before anything was written: `checkShapesAgainstScene` reports no disagreement both when every shape
    // agreed and when the host answered for none, so these are the counts compared (24 names on a 24-node chart is a checked mapping,
    // 0 an unchecked one).
    checked: { names: read.names, sizes: read.sizes },
    // The raw readings behind `checked`: zero names is a chart the deck builder drew, a host that withheld them, or a read that
    // threw; zero sizes is an edit that wrote no geometry and so never asked.
    host: seen.host,
  });
  return landed;
}

/**
 * Redraw a chart by writing only what changed, or say no. The normal update deletes every shape and adds each back, which on
 * PowerPoint for the web costs ~50 seconds for a 24-shape chart, though a retitle changes one node of twenty-four.
 *
 * Returns the target to hand back only when the chart is now correct on the slide. Every other answer is false, and the caller redraws
 * the chart, after settling a write that started and did not finish (`seen.writing`). It refuses, before any write, when:
 *
 * - the chart carries no stored config, so there is no old scene to diff;
 * - the stored config does not parse, or renders to a different node count than
 *   the shapes the chart actually has;
 * - the scene fingerprint is missing or does not match what the stored config
 *   renders to NOW — the engine has changed since this chart was drawn, and the
 *   scene being diffed is not the one on the slide;
 * - `planSceneUpdate` refuses (the scenes are not node-compatible);
 * - any shape it would have to write to is one the host will not confirm;
 * - a shape carries another node's name (a child brought to the front), or —
 *   only when geometry has to be written — a rect is not the size the stored
 *   config draws (the user resized the chart). The fingerprint vouches for the
 *   config and the tags, never for the shapes, so these are asked of the shapes:
 *   see `checkShapesAgainstScene`.
 *
 * Whichever way it says no, `seen` carries what the shapes said about a resize, so the redraw can be drawn at the person's size
 * (`keepResizedSize`).
 *
 * The tag writes ride in the same sync as the property writes, deliberately: a chart whose picture is new and whose config is old
 * would silently revert the edit when re-opened, so if the host refuses the batch nothing has been deleted and the redraw does the
 * whole job.
 */
export async function tryInPlaceUpdate(
  context: PowerPoint.RequestContext,
  entry: {
    it: { scene: Scene; target: EditTarget; opts?: InsertOptions };
    old: PowerPoint.Shape;
    parts: PowerPoint.Shape[];
    /** The parts the slide's own collection listed, when the by-id lookups were refused. */
    listedParts?: (PowerPoint.Shape | undefined)[];
    /** A grouped chart's members, read in the resolve sync. See `queueGroupMembers`. */
    groupMembers?: PowerPoint.ShapeScopedCollection;
    /** The config and scene-fingerprint tags, read in the same sync. */
    wasConfig?: PowerPoint.Tag;
    wasScene?: PowerPoint.Tag;
  },
  opts: InsertOptions,
  seen: SeenOnTheSlide,
): Promise<EditTarget | false> {
  const { it, old } = entry;
  const tags = {
    config: entry.wasConfig && configTagValue(entry.wasConfig),
    scene: entry.wasScene && tagValue(entry.wasScene),
  };
  // Syncs are counted here (`run.syncs`, beside the calls it counts), so a context counter that cannot see this path cannot read as a
  // measurement of zero.
  const run = { syncs: 0, ms: [] as number[] };
  // Each sync's own duration: a mean cannot tell one slow sync from several uniformly slow ones, and they want opposite fixes.
  const syncMs: number[] = run.ms;
  // The context's wear: `updateChartsInSlides` holds ONE context across all its charts, so this rises chart by chart within a run.
  const syncsAtStart = syncsOf(context);
  // The elapsed time of the update. `same scale across the deck` is the most expensive scenario in a round and runs entirely through
  // here, which the draw path's batch timings do not cover.
  const startedAt = Date.now();
  // Say WHY, every time it declines: a silent `return false` is indistinguishable from the code not being there, and the reasons call
  // for different next steps (a fact about the design, a fact about the host, or an engine change handled correctly).
  const no = (why: string, extra?: Record<string, unknown>): false => {
    // `seen.host` is set once the shapes have been read; a decline before that
    // has nothing from the host to add.
    trace("draw", "not updating in place — redrawing instead", {
      why,
      ...extra,
      ...(seen.host && { host: seen.host }),
    });
    return false;
  };
  if (!it.opts?.tagData) return no("this update carries no config to write");
  // A picture is not in the scene, so the scene cannot decide this update: `render: "image"` on the config does not produce a picture
  // (the renderer does that only when handed `pictureBase64`), so collapsing a chart to a picture builds the SAME scene, the differ
  // compares identical nodes, writes nothing and reports success while the slide keeps its native shapes. The auto-picture fallback is
  // what the add-in reaches for when the host has already failed to draw shapes, so that path must not be skipped. Refused rather
  // than taught: the fast path writes a closed set of properties per node kind, and a picture fill is none of them.
  if (it.opts.pictureBase64) {
    const declined = no("this update draws a picture, which is not in the scene the differ compares");
    // What was done to the chart by hand is read all the same, for the redraw to keep.
    measureResize(entry, seen);
    return declined;
  }
  if (!tags.config) return no("the chart carries no stored config to diff against");
  const found = findShapesForNodes(entry, no);
  // No size is read as the person's off a chart that a write left part-way: its shapes have two scenes' sizes.
  const begun = isBegun(tags.scene ?? "");
  if (!found) {
    if (!begun) measureWhole({ config: tags.config, scene: tags.scene }, old, seen);
    return false;
  }
  const { anchor, parts } = found;
  const stored = checkStoredScene(tags.config, tags.scene, parts, no);
  if (!stored) {
    if (anchor) measureUnvouched(tags.config, it.target.origin, [anchor, ...parts], seen, begun);
    return false;
  }
  const planned = planInPlaceWrite(it, old, anchor, parts, stored, seen, no);
  if (!planned) return false;
  return await writeInPlaceAndReport(
    { context, it, old, opts, seen, no, run, syncMs, syncsAtStart, startedAt },
    anchor,
    planned,
    stored,
    tags.config,
  );
}

/**
 * WHAT A CHART'S SHAPES SAY OF A HAND RESIZE, with nothing written: the measurements `tryInPlaceUpdate` takes on its way to a
 * redraw, for a path that draws the chart by other means (a picture, a rebuilt slide). One reader, so a dragged label, a
 * deleted title or an ungrouped chart is read the same way whichever path draws it.
 */
export function measureResize(entry: Parameters<typeof tryInPlaceUpdate>[1], seen: SeenOnTheSlide): void {
  const { it, old } = entry;
  const config = entry.wasConfig && configTagValue(entry.wasConfig);
  if (!config) return;
  const scene = entry.wasScene && tagValue(entry.wasScene);
  const quiet: Decline = () => false;
  const begun = isBegun(scene ?? "");
  const found = findShapesForNodes(entry, quiet);
  if (!found) {
    if (!begun) measureWhole({ config, scene }, old, seen);
    return;
  }
  const { anchor, parts } = found;
  const stored = checkStoredScene(config, scene, parts, quiet);
  if (stored) measureShapes(stored.prev, stored.begun, anchor ? old : undefined, [anchor ?? old, ...parts], seen);
  else if (anchor) measureUnvouched(config, it.target.origin, [anchor, ...parts], seen, begun);
}
