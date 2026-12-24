/**
 * Updating a drawn chart in place instead of redrawing it.
 */
import type { Scene } from "../core/scene";
import { clampDim } from "../core/chart";
import type { ChartConfig } from "../core/types";
import {
  checkShapesAgainstScene,
  fullWritePlan,
  liveScaleOfScene,
  planSceneUpdate,
  sceneFingerprint,
  sizesOfAHalfWrite,
  type SceneUpdatePlan,
  type ShapeMismatch,
} from "../core/scene-diff";
import { trace } from "../core/trace";
import { isConfirmedMember, isLive, loadedValue, tagValue } from "./office-proxy-read";
import { errorText } from "./office-error-text";
import type { EditTarget, InsertOptions } from "./render-types";
import { buildStoredScene } from "./scene-limit";
import { groupScaleIfMembersSilent, hostEvidence, type SeenOnTheSlide, type WriteStarted } from "./shape-evidence";
import { boundedSync } from "./host-deadline";
import { syncsOf } from "./host-run";
import { groupMembersInOrder } from "./group-members";
import { cornerAfterEdit, frameOrigin } from "./frame-origin";
import { CHART_ORIGIN_TAG, CHART_SCENE_TAG, CHART_TAG, configTagValue } from "./chart-tags";
import { applyAltText, applyNodeInPlace } from "./shape-draw";
import { canRotate } from "./host-support";
import { nextBatchSize, noteShapeMs, startBatchSize } from "./batch-pace";

/**
 * How many shapes an in-place update writes before it syncs.
 *
 * SIX, because nine is the largest write this host has been MEASURED to take.
 * Round 151 at a share limit of 0.6 (since removed) wrote nine shapes per chart, completed
 * 13/13 and ran 31 seconds faster than its control; round 150 at 0.8 wrote
 * eighteen and crashed PowerPoint six times over.
 *
 * Six is UNDER the measured-safe figure rather than at it, and deliberately
 * low enough to bite at 0.6 — a chunk size nothing ever reaches is not a
 * mechanism, it is a comment, and the next round could not tell whether
 * chunking works at all.
 *
 * A HOST-PACING number, like `RASTER_GAP_MS`. Neither is tuned; both are the
 * smallest step observed to work, and both should move only when a round says
 * so.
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

/**
 * THE REDRAW THAT KEEPS THE PERSON'S SIZE.
 *
 * `tryInPlaceUpdate` declines to write geometry onto a chart the person has
 * resized (r2-2), and the redraw that followed drew it again at the size the
 * config gives it: the chart snapped back to the size it was DRAWN at, on any
 * edit that moved a bar, and Ctrl+Z was the only way to the person's. The
 * decision is that an edit after a resize keeps the resize. So the redraw is
 * built at the size the shapes had.
 *
 * `scale` is the factor the person stretched the rects by, and every member
 * scales by the same one, so it is also the factor for the config's frame: the
 * chart is laid out afresh at `width * x` by `height * y`. The group's box lands
 * within a few points of the one the person made, not on it, because the ink
 * margin does not scale; and the layout is a re-layout and not a stretch, so
 * fonts keep their size, as they do when PowerPoint resizes a group.
 *
 * Measured by the caller's resolve sync, which already loads every member's width
 * and height: nothing is read from the host here, and the common path (a chart
 * nobody resized, which never gets a `scale`) is untouched.
 *
 * ── THE ADOPTED SIZE IS WRITTEN INTO THE CONFIG TAG, and it has to be ─────────
 * The config is the source of truth for what the shapes are: the next update
 * rebuilds the scene from the stored config and checks it against the stored
 * fingerprint before it trusts the shapes. A redraw at the person's size that
 * left the old width in the tag would store a fingerprint no rebuild of that tag
 * reproduces, and every later edit would decline the in-place path for good. So
 * the config that is drawn is the config that is stored, and it carries the size.
 *
 * ── AND IT IS ONLY TAKEN WHEN THE CALLER HAS NOT ASKED FOR ANOTHER ────────────
 * A scene whose canvas is not the stored one's was built at a size somebody
 * chose (the pane's Width field), and that choice beats a measurement. The
 * caller's scene must also be what its own config builds: this rebuilds from
 * `tagData`, so a caller that hands a scene its config does not produce would
 * have the chart drawn from something it never made. Both mean `null`, which is
 * "draw what you were given", as before. So does a picture update, whose raster
 * was taken at the old size and would be stretched by a larger scene.
 *
 * The caller learns the size through `EditTarget.size`.
 */
export function keepResizedSize(
  it: { scene: Scene; target: EditTarget; opts?: InsertOptions },
  seen: SeenOnTheSlide,
): { it: typeof it; size: { width: number; height: number } } | null {
  const { prev, scale } = seen;
  const tagData = it.opts?.tagData;
  if (!prev || !scale || !tagData || it.opts?.pictureBase64) return null;
  if (it.scene.width !== prev.width || it.scene.height !== prev.height) return null;
  // Tenths of a point: the host reads sizes back to about that, and a width of
  // 959.99999 in the config the person sees in the pane is noise.
  const fit = (side: number, factor: number) =>
    factor === 1 ? side : clampDim(Math.round(side * factor * 10) / 10, side);
  try {
    const asked = JSON.parse(tagData) as ChartConfig;
    if (sceneFingerprint(buildStoredScene(asked)) !== sceneFingerprint(it.scene)) return null;
    const size = { width: fit(prev.width, scale.x), height: fit(prev.height, scale.y) };
    if (size.width < KEPT_MIN_WIDTH || size.height < KEPT_MIN_HEIGHT) return null;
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
 * A chart's shapes as an in-place update maps them, off what the resolve read: the tagged shape and `shapes[n]` drawing node `n`
 * (the group's members in order for a grouped chart, whose first member is node 0 and whose group is the tagged shape). Undefined when
 * the resolve left no way to map them. Used to read the same chart again in a fresh context (`half-write.ts`).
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
  await boundedSync(context, what);
  into.push(Date.now() - at);
}

/**
 * The plan that rewrites EVERY shape, when what the shapes read is what a half-written chart looks like and not a person's resize.
 *
 * An update that stopped part-way (a sync the host never answered) leaves some shapes at the new scene's size and the rest at the
 * stored one's, and the next update used to read that as "the chart was resized since it was drawn", redraw it, and stall again: the
 * chart never healed (live, 2026-12-23). `sizesOfAHalfWrite` tells the two apart; the repair is the full rewrite, every property of
 * every node, which makes the chart one scene whatever it was before. Undefined for everything else, which is declined as before.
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
    // Said, because "the chart was resized" is also what the redraw's own trace line says, and which test refused was not in it.
    trace("draw", "not healing the chart in place: its sizes read as a resize, not a half write", { why: verdict.why });
    return undefined;
  }
  const full = fullWritePlan(prev, next, canRotate());
  if (!full) trace("draw", "not healing the chart in place: a node of it cannot be written in place", {});
  return full ?? undefined;
}

/**
 * The writes of an in-place update: the changed shapes in chunks of at most `IN_PLACE_WRITES_PER_SYNC` (the first a small one, then the size the last sync's time allows), then the tags, then (when the corner
 * may have moved) the origin tag. Throws what a failing sync throws; answers the target the chart now has, or "unreadable" when the
 * host would not say where the corner went (everything was written by then).
 *
 * NOT ATOMIC, AND THE COMMENT THAT SAID IT WAS SAFE WAS WRONG. A chunk that throws leaves the chart half updated, and "the caller's
 * next move is the redraw" is no repair: the redraw is a draw-first one that leaves the old chart alone when it fails, and a host that
 * never answers the sync has often still run it. The chart is then neither scene. The caller marks `seen.writing` BEFORE the first
 * write, and `half-write.ts` reads the shapes back to say which scene they are at.
 *
 * IN CHUNKS, because what this host refuses is size, not share (round 150 crashed PowerPoint six times writing eighteen shapes per
 * chart; nine is measured safe, six is the chunk). THE TAGS RIDE THE LAST CHUNK when nothing is read back after them (the corner
 * cannot have moved), one sync fewer per retitle or recolour; that leans on the host running a batch's commands in order.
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
  const queueTags = () => {
    old.tags.add(CHART_TAG, tagData);
    old.tags.add(CHART_SCENE_TAG, sceneFingerprint(it.scene));
    applyAltText(old, opts);
  };
  // Small first, then what the last sync measured decides (`batch-pace.ts`), never over `IN_PLACE_WRITES_PER_SYNC`. A write is a
  // fact of its slide: its own key, apart from the draws', whose shapes cost more to add than these cost to change.
  const paceKey = it.target.slideId ? `write:${it.target.slideId}` : undefined;
  let chunk = startBatchSize(paceKey, IN_PLACE_WRITES_PER_SYNC);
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
  const moved = cornerAfterEdit(it.target, old, dx, dy);
  if (moved === "unreadable") return "unreadable";
  if (moved) {
    // Only when the corner really moved: its own sync, after the config and fingerprint, for the reason they are after the shapes.
    old.tags.add(CHART_ORIGIN_TAG, JSON.stringify([dx, dy, moved.left, moved.top]));
    run.syncs++;
    await timedSync(context, "writing the chart's origin tag after an in-place update", run.ms);
    landed = moved;
  }
  return landed;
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
    groupMembers?: PowerPoint.ShapeScopedCollection;
  },
  no: Decline,
): { anchor: PowerPoint.Shape | undefined; parts: PowerPoint.Shape[] } | false {
  const { it, groupMembers } = entry;
  let parts = entry.parts;
  // Grouped charts land here: their shapes are inside the group and the parts
  // tag does not list them, so there is nothing to write to. Named separately
  // from a missing fingerprint because it is permanent for that chart, not a
  // one-off.
  // NO PARTS TAG IS NOT NO PARTS. A grouped chart never gets a tag — its shapes
  // live inside the group — so read them off the group instead. This is the one
  // reason the in-place update never ran: 18 of 21 charts in round 142 were
  // grouped, and every one of them was refused here.
  //
  // The one-for-one check below is unchanged and is what makes this safe: a
  // group whose members do not line up with the scene is refused exactly as a
  // short parts tag already is.
  //
  // AND THE ANCHOR COMES WITH THEM. For a parts-list chart the tagged shape IS
  // node 0; for a grouped chart the tagged shape is the GROUP and node 0 is the
  // group's first member. Using the group as node 0 wrote the anchor's
  // properties onto the group itself — see `anchorShape` below.
  let anchor: PowerPoint.Shape | undefined;
  if (!parts.length) {
    const members = groupMembersInOrder(groupMembers);
    if (members.length) [anchor, ...parts] = members;
  }
  if (!parts.length)
    return no("the chart has no parts list and no readable group members, so its nodes cannot be mapped to shapes", {
      // WHAT WAS OBSERVED, not only what was concluded. This decline has fired
      // exactly once per round since round 151 — deterministic, reproducible,
      // and completely undiagnosable, because the trace carried the sentence and
      // nothing else. Twelve rounds of a known defect with no evidence attached
      // to any of them.
      //
      // `groupMembersInOrder` returns `[]` for three different reasons and this
      // is where they have to be told apart: the resolve sync queued no member
      // collection at all (`collection: "absent"` — the chart was not read as
      // grouped), the host would not load the collection's items
      // (`members: null`), or it loaded and held fewer than two
      // (`members: 0` or `1`, which cannot be a chart). Three different next
      // steps, one silent sentence.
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
): { prev: Scene; scene: string } | false {
  // States the CONDITION, not a story about how it arose. This said "it was
  // drawn by an older build" for six rounds about charts the current build had
  // just drawn — the deck writer had never stamped the tag — and the journal
  // repeated the framing back. A refusal cannot know why the tag is missing.
  if (!sceneTag) return no("the chart carries no scene fingerprint to compare against");
  let prev: Scene;
  try {
    prev = buildStoredScene(JSON.parse(config) as ChartConfig);
  } catch {
    return no("the stored config will not parse");
  }
  // The shapes have to line up with the nodes ONE FOR ONE, because that is how
  // they are found: the anchor is node 0 and the parts tag lists the rest in
  // drawing order. A chart whose parts tag is short — one the host would not
  // read back when it was drawn — has no usable mapping at all.
  if (prev.nodes.length !== parts.length + 1)
    return no("the parts list does not match the scene one for one", {
      parts: parts.length + 1,
      nodes: prev.nodes.length,
    });
  if (sceneFingerprint(prev) !== sceneTag) return no("the stored config no longer renders to the scene that was drawn");
  return { prev, scene: sceneTag };
}

/** What the planning step decided: the shapes in node order, which of them to write, whether that heals a half write, and what was read. */
interface InPlacePlan {
  shapes: PowerPoint.Shape[];
  plan: SceneUpdatePlan;
  healed: boolean;
  read: ReturnType<typeof checkShapesAgainstScene>;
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
  prev: Scene,
  seen: SeenOnTheSlide,
  no: Decline,
): InPlacePlan | false {
  // `anchor` for a grouped chart, `old` for a parts-list chart, where the tagged
  // shape IS node 0. Getting this wrong does not refuse — it writes node 0 onto
  // the wrong object — so it is chosen once, here, and not re-derived.
  const anchorShape = anchor ?? old;
  const shapes = [anchorShape, ...parts];
  const liveShapes = shapes.map((s) => ({
    name: loadedValue(() => s.name),
    width: loadedValue(() => s.width),
    height: loadedValue(() => s.height),
  }));
  // HOW FAR THE PERSON HAS STRETCHED THE CHART, measured HERE and not at the
  // size check below, because that check is reached by only one of the ways this
  // function says no. A new category, a second series or a switched kind is
  // declined as "not node-compatible" or "too much changed" before any size is
  // looked at, and those are the edits people make most — so reading the factor
  // only where the size check refuses would keep the resize for a value change
  // and lose it for an added row. The mapping is vouched for by this point (one
  // for one, and the fingerprint says the rebuilt scene is the drawn one), and
  // nothing has been written yet, so the shapes are exactly as the person left
  // them. Handed back to the caller, which owns the redraw: see
  // `keepResizedSize`. Pure arithmetic over values already loaded.
  seen.prev = prev;
  seen.host = hostEvidence(prev, anchor ? old : undefined, shapes);
  // THE GROUP'S OWN BOX, but only for a host whose members said nothing about
  // size (see `groupScaleIfMembersSilent`). The tagged shape is the group exactly
  // when `anchor` came out of it.
  const byGroup = groupScaleIfMembersSilent(prev, anchor ? old : undefined, liveShapes);
  seen.scale = liveScaleOfScene(prev, liveShapes) ?? byGroup ?? undefined;
  const planned = planSceneUpdate(prev, it.scene, canRotate());
  if (!planned) return no("the two scenes are not node-compatible");
  let plan: SceneUpdatePlan = planned;
  // NO SHARE LIMIT. Any node-compatible change is written in place, however
  // many nodes it touches. This used to decline above 80% changed ("a redraw is
  // the better-tested way"); measured on the real host on 2026-12-23 that is
  // backwards: 34 of 40 shapes, written in seven syncs of at most six, took 37
  // to 40 s and finished "Done." 4 of 4, while the redraw of the same edit took
  // 87 to 133 s and failed or swapped the slide 2 of 4 times. What kept the host
  // up was always the size of one sync (`IN_PLACE_WRITES_PER_SYNC`), not the
  // share. Evidence: docs/evidence/live-2026-12-23.md (lim).
  if (!it.scene.nodes.length) return no("the chart has no parts to write");
  // Only shapes the host CONFIRMED. `isLive` is the same test the delete path
  // uses before touching anything, and for the same reason: writing to a shape
  // the host would not answer for is how an update comes to edit something that
  // is not ours.
  // A grouped chart's shapes ALL came out of the group's collection, so they are
  // confirmed by having an id; an id-resolved parts list is confirmed by not
  // being a null object. Using the null-object test on a collection item refuses
  // every write to a grouped chart, which is how this was first written.
  const confirmed = anchor ? isConfirmedMember : isLive;
  if (plan.changed.some((n) => !confirmed(shapes[n])))
    return no("the host would not confirm every shape that had to change", { changed: plan.changed.length });
  // WHAT IS ACTUALLY ON THE SLIDE, asked of the shapes. Everything above vouches
  // for the scenes and the tags and for nothing a person can change by hand: the
  // member count survives a child brought to the front, a bar renamed in the
  // Selection Pane and a corner drag alike. `writesGeometry` because a resize
  // only does damage to a shape whose geometry is written — a retitle, a recolour
  // or a font change leaves a stretched chart consistently stretched, and
  // redrawing for it would throw the person's resize away for nothing.
  const writesGeometry = plan.parts.some((p) => p.includes("box"));
  const read = checkShapesAgainstScene(prev, liveShapes, { sizes: writesGeometry });
  // A CHART AN EARLIER UPDATE LEFT HALF WRITTEN is not a chart somebody resized: it is rewritten whole, in place (`halfWrittenPlan`).
  const healed = halfWrittenPlan(prev, it.scene, liveShapes, { plan, read });
  if (healed) {
    plan = healed;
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
  return { shapes, plan, healed: !!healed, read };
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
  const { shapes, plan, healed, read } = planned;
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
  // `changed` and `of` ONLY. This used to also report
  // `saved: nodes * 2 - changed`, a cost model asserting that a redraw costs two
  // host calls per node and an in-place write one call per changed node.
  //
  // The host's own statement list refutes the second half. Writing ONE node
  // emitted roughly twenty statements — left, top, width, height, fill,
  // fill.clear, lineFormat, textFrame, textRange, text, wordWrap, four font
  // properties, paragraphFormat, name, tags — so "1 call" was never true, and
  // nothing ever measured the first half either. Taken at face value the
  // formula says an in-place update is cheaper whenever `changed < 2 * total`,
  // which is ALWAYS, and that contradicted the share limit that sat beside
  // it — itself documented as untuned. Two unmeasured numbers disagreeing.
  //
  // A benefit nobody measured should not be printed as data. `changed` of `of`
  // is the measurement; anyone reading "1 of 24" can see the saving without
  // being told a number for it.
  /**
   * `syncs` HERE MEANS THIS CHART'S SYNCS, and `syncs` on the deck-scan lines
   * means the ROUND'S RUNNING TOTAL. One key, two quantities.
   *
   * Nothing is wrong with either number; the collision is. A query that takes
   * the last `syncs=` in a crash record mixes them and comes out bimodal —
   * median 2, p75 1900 — which is two populations, not a distribution. That
   * cost two wrong readings on 2026-09-09 before the third one scoped to the
   * message and got the answer.
   *
   * ANY QUERY ON THIS KEY MUST SCOPE TO THE MESSAGE. Renaming this one would be
   * cleaner and is deliberately not done: 400 archived rounds carry it, and a
   * rename buys tidiness at the price of comparing them.
   */
  trace("draw", "updated only the shapes that changed", {
    changed: plan.changed.length,
    of: it.scene.nodes.length,
    // Measured, not inferred. `changed` of `of` says how much work was skipped;
    // this says what the work that remained actually took. Together they are the
    // only numbers from which the threshold above could ever be tuned.
    ms: Date.now() - startedAt,
    // WHICH SLIDE, because without it one open question cannot be answered by any
    // number of rounds.
    //
    // Round 198 timed `same scale across the deck` and chart 1/8 cost 39355ms
    // against ~18000ms for charts 4/8-8/8 at identical `changed` and `of` — about
    // 21s of excess on the first chart of a run. Two explanations survive its own
    // data. "The first update after a deck scan is cold" is NOT one of them: the
    // three single-chart updates elsewhere in that round began 1020ms, 581ms and
    // 3243ms after a scan — nearer one than chart 1/8 was — and every one landed
    // on the fit with no excess at all.
    //
    // What is left is position in the run, which the `chart` field above already
    // carries, and THE SLIDE ITSELF: a chart on a slide holding more shapes costs
    // more to touch, which this file measures elsewhere at 4.7x. Without the id
    // those two are indistinguishable however long the loop runs.
    slideId: it.target.slideId,
    // How many syncs THIS update issued. With `IN_PLACE_WRITES_PER_SYNC` at 6,
    // a chart changing 18 shapes should always issue 3 write syncs plus 1 for
    // the tags — first chart or not — so if the first chart is dearer at the
    // same count, its syncs are SLOWER rather than more numerous.
    //
    // `contextSyncs` is deliberately gone rather than shipped reading 0: the
    // global counter cannot see this path at all, and a field that is always
    // zero is read as a measurement of zero.
    syncs: run.syncs,
    // How many syncs the shared context had already spent before this chart.
    // Counted locally as well, so a future blindness in the WeakMap shows up as
    // a DISAGREEMENT between the two rather than as a quiet zero.
    contextSyncs: syncsAtStart,
    // In order. The last one carries the tags — the config's, or the origin tag's
    // when the edit moved the chart's corner; with `tagsRideLast` it is the last
    // shape chunk — and the ones before it are the shape writes, `IN_PLACE_WRITES_PER_SYNC` at a time.
    syncMs,
    // WHAT THE SHAPES WERE ASKED BEFORE ANYTHING WAS WRITTEN. `checkShapesAgainstScene`
    // returns no disagreement both when every shape agreed and when the host
    // answered for none of them, and a success line that cannot tell those apart
    // would read a host that never answers as a host that always agrees. These
    // are the counts compared: 24 names on a 24-node chart is a checked mapping,
    // 0 is an unchecked one.
    checked: { names: read.names, sizes: read.sizes },
    // AND WHAT THE HOST ACTUALLY RETURNED, because `checked` cannot say why it
    // counted nothing. Zero names is a chart the deck builder drew (default
    // names are no evidence), a host that withheld them, or a read that threw;
    // zero sizes is an edit that wrote no geometry and so never asked. The raw
    // readings, and how many of the shapes answered each, tell those apart.
    host: seen.host,
  });
  return landed;
}

/**
 * Redraw a chart by writing only what changed, or say no.
 *
 * The add-in's normal update deletes every shape and adds every shape back. On
 * PowerPoint for the web that costs ~50 seconds for a 24-shape chart, and the
 * measured diffs say almost none of it is needed: a retitle changes one node of
 * twenty-four, a single edited data point changes two.
 *
 * Returns the target to hand back only when the chart is now correct on the
 * slide. Every other answer is false, and false means the caller deletes and
 * redraws exactly as it always has — so this can only ever make an update
 * faster, never wrong. It refuses when:
 *
 * - the chart carries no stored config, so there is no old scene to diff;
 * - the stored config does not parse, or renders to a different node count than
 *   the shapes the chart actually has;
 * - the scene fingerprint is missing or does not match what the stored config
 *   renders to NOW — the engine has changed since this chart was drawn, and the
 *   scene being diffed is not the one on the slide;
 * - `planSceneUpdate` refuses, or the change is too much of the chart to be
 *   worth it;
 * - any shape it would have to write to is one the host will not confirm;
 * - a shape carries another node's name (a child brought to the front), or —
 *   only when geometry has to be written — a rect is not the size the stored
 *   config draws (the user resized the chart). The fingerprint vouches for the
 *   config and the tags, never for the shapes, so these are asked of the shapes:
 *   see `checkShapesAgainstScene`.
 *
 * Whichever way it says no, `seen` carries what the shapes said about a resize,
 * so the redraw that follows can be drawn at the person's size and not at the
 * one the chart was drawn at: see `keepResizedSize`.
 *
 * The tag writes ride in the same sync as the property writes, deliberately. A
 * chart whose picture is new and whose config is old is the worst outcome
 * available here — re-opening it would silently revert the edit — so if the
 * host refuses the batch, nothing has been deleted, this returns false, and the
 * redraw does the whole job.
 */
export async function tryInPlaceUpdate(
  context: PowerPoint.RequestContext,
  entry: {
    it: { scene: Scene; target: EditTarget; opts?: InsertOptions };
    old: PowerPoint.Shape;
    parts: PowerPoint.Shape[];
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
  // HOW MANY SYNCS THIS UPDATE ISSUES, counted here rather than read from
  // `syncsPerContext` — and the reason is a correction to the commit before this
  // one.
  //
  // That commit emitted `syncsOf(context)` on the trace line in `writeInPlaceAndReport` to split the first-chart
  // cost two ways: more syncs, or slower syncs. Round 202 came back with
  // `syncs: 0, contextSyncs: 0` on all eight charts — a 37-second update that
  // issues no syncs is not a finding, it is a broken gauge, and ZERO THERE
  // MEANT NOT MEASURED.
  //
  // The cause is that this path synced through `step(…, () => context.sync())`
  // directly, and only `boundedSync` increments the WeakMap. The docstring on
  // `syncsPerContext` says "Every sync in this file goes through boundedSync,
  // which is what makes one counter enough" — there are 27 `boundedSync` call
  // sites and 74 direct `context.sync()` calls, so about three quarters of this
  // file's syncs have never been counted, this path among them.
  //
  // A local count cannot go blind the same way: `run.syncs` is incremented beside the
  // calls it counts (`writeInPlace`) and read where the trace line is written (`writeInPlaceAndReport`).
  //
  // `syncsPerContext` was built for exactly this question and has only ever
  // been emitted on the GROUPING path (three sites), never here — while the
  // comment that introduced it is about this scenario: "same scale across the
  // deck degrades chart by chart inside a single context … that is the shape of
  // a context wearing out, and updateChartsInSlides was deliberately made ONE
  // context flat in N, so this project's own perf work is the suspect."
  //
  // The timing added in 05a27fd says the first chart of a run costs ~20s more
  // than the fit predicts while every later chart lands on it, and that three
  // explanations are already dead: not the slide (charts 1-3 share one and only
  // the first is dear), not a post-scan cold start, and not a per-pane warmup
  // (the round's first update is a cheap solo one, 95s earlier).
  //
  // What it cannot say is WHY, and there are two shapes: the first update
  // issues MORE SYNCS, or it issues the same number and they are SLOWER. One is
  // our batching, the other is the host. These two numbers separate them.
  const run = { syncs: 0, ms: [] as number[] };
  // EACH SYNC'S OWN DURATION, because the average cannot tell two different
  // worlds apart and they want opposite fixes.
  //
  // Round 203 measured the first chart of a run at 4 syncs and 10959ms each,
  // against 4 syncs and ~5100ms for every later chart — same count, slower
  // syncs, so the cost is host-side rather than our batching. But 10959 is a
  // MEAN over four. One slow sync of ~28.5s with three normal ones averages to
  // exactly the same number as four uniformly slow ones.
  //
  // If it is one, a cheap warm-up sync before the run might absorb it for the
  // price of a 5ms round-trip. If it is all four, a warm-up buys nothing and
  // the fix is elsewhere. Proposing either from the mean would be the defect
  // this file keeps recording: a number asserted about a population it does
  // not describe.
  const syncMs: number[] = run.ms;
  // AND THE CONTEXT'S WEAR, which is a real number again as of this commit.
  //
  // It was removed one commit ago for reading 0 on every chart of a 37-second
  // update: this path synced through `step(…, () => context.sync())` and only
  // `boundedSync` increments the WeakMap, so the counter could not see it. The
  // five labelled sites in this file now go through `boundedSync`, these two
  // among them, so the count is live on exactly the path the counter was
  // written to measure.
  //
  // `updateChartsInSlides` holds ONE context across all N charts, so this rises
  // chart by chart within a run — which is the decay curve its own docstring
  // describes and nothing has ever been able to plot.
  const syncsAtStart = syncsOf(context);
  // WHAT THIS PATH COSTS, which nothing has ever recorded.
  //
  // `same scale across the deck` is the most expensive scenario in the round —
  // 166s median, 38% of it — and it runs entirely through here: eight charts,
  // eight `updated only the shapes that changed` lines, and NOT ONE `batch
  // issued`. So the draw path's batch timings, which this repo now pools across
  // 2,900 samples, do not cover the product's largest latency cost at all.
  //
  // The comment on the trace below is right that a computed "saving" must not be
  // printed as data. Elapsed time is not a computed saving — it is the
  // measurement that comment is asking for, and it is what the share limit (since removed)
  // needed to stop being, in its own words, untuned.
  const startedAt = Date.now();
  // Say WHY, every time it declines.
  //
  // The first real round on a build carrying this path produced not one line —
  // no success, no refusal — which is indistinguishable from the code not being
  // there at all, and left the reason to be reasoned out from grouping traces
  // and a deck inventory. That is the sixth failure-only field this repo has
  // built, and the first one written by the same session that wrote the rule
  // down. The reasons are not interchangeable: "this chart is grouped, so there
  // is no node-to-shape mapping" is a fact about the design, "the host would not
  // read the shape ids back" is a fact about the host, and "the fingerprint did
  // not match" means an engine change is being handled correctly. Three
  // different next steps, one silent `return false`.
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
  // A picture is not in the scene, so the scene cannot decide this update.
  //
  // `render: "image"` on the config does NOT produce a picture — the renderer
  // takes that path only when handed `pictureBase64` — so collapsing a chart to
  // a picture builds the SAME scene it already has. The differ compared 24
  // nodes to 24 identical nodes, answered "nothing changed", wrote nothing, and
  // reported success. Round `89675b6` is the case: `updated only the shapes
  // that changed {changed: 0, of: 24}` on the collapse, and the slide still
  // held its 24 native shapes afterwards.
  //
  // Costly beyond the self-test, because the auto-picture fallback is what the
  // add-in reaches for when this host has ALREADY failed to draw shapes — so
  // the one path that exists to rescue a struggling host was the one being
  // skipped, silently, with a success reported to the user.
  //
  // Refused rather than taught to handle it: the fast path writes a closed set
  // of properties per node kind (rect, text, line, arrowhead), and a picture fill is none of them.
  if (it.opts.pictureBase64) return no("this update draws a picture, which is not in the scene the differ compares");
  if (!tags.config) return no("the chart carries no stored config to diff against");
  const found = findShapesForNodes(entry, no);
  if (!found) return false;
  const { anchor, parts } = found;
  const stored = checkStoredScene(tags.config, tags.scene, parts, no);
  if (!stored) return false;
  const planned = planInPlaceWrite(it, old, anchor, parts, stored.prev, seen, no);
  if (!planned) return false;
  return await writeInPlaceAndReport(
    { context, it, old, opts, seen, no, run, syncMs, syncsAtStart, startedAt },
    anchor,
    planned,
    stored,
    tags.config,
  );
}
