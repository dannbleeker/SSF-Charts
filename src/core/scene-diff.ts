/**
 * What actually changed between two renderings of the same chart. The add-in used to redraw a chart by deleting and
 * re-adding every shape, which is the most expensive thing it does on PowerPoint for the web, and a retitle moves one
 * text box's string. This module decides, from the two scenes alone, whether the difference can be applied to the
 * shapes already on the slide, and says no whenever anything is less than obvious. Pure, so the decision can be
 * checked without a PowerPoint: on this host the decision is where the safety lives, and the host calls are just
 * hands.
 */

import type { ArrowheadNode, LineNode, Scene, SceneNode } from "./scene";
import { arrowheadBox, arrowheadFrame, dashKind, segmentShape } from "./geometry";
import { minOf } from "./agg";

/**
 * Node kinds whose every drawn property can be written back onto an existing shape, exactly as `addNode` would have
 * set it. The list is short on purpose: each is ONE shape made with a closed set of property writes (left, top,
 * width, height, rotation, fill, line, name; plus string, font and alignment for text), so an in-place applier can
 * mirror them line for line. A line's and an arrowhead's "baked" geometry is only a box and a turn (`segmentShape`,
 * `arrowheadFrame`; rotation needs PowerPointApi 1.10); what a property write cannot do is change WHICH shape it is
 * (see `segmentChangeInPlace`). Everything else is geometry baked
 * at creation, such as a polygon's outline or a wedge's fan of triangles (of rectangles for a ring), with nothing to
 * write to.
 */
const UPDATABLE = new Set<SceneNode["kind"]>(["rect", "text", "line", "arrowhead"]);

/** Whether every changed property of this kind can be written to a live shape. */
export function isUpdatableKind(kind: SceneNode["kind"]): boolean {
  return UPDATABLE.has(kind);
}

/**
 * A stable fingerprint of a scene's nodes: written when the chart is drawn, checked when it is updated. An update
 * rebuilds the OLD scene from the stored config, which equals what is on the slide only while the engine has not
 * changed (a new default colour, an extra gridline); without the check the diff would call those nodes unchanged and
 * leave the old rendering on the slide forever. A mismatch (a different engine, a hand-edited tag, a chart from
 * another deck) takes the full redraw.
 *
 * FNV-1a over the same JSON the diff compares, so the hash cannot disagree with the comparison it guards. Not a
 * security boundary: a forged fingerprint only buys the redraw path.
 *
 * A scene with a solid sloped line is marked apart (a line chart, a combo, a stack's connectors, a radar, a pie's
 * leaders): a chart a generated file drew before such a line became a turned rectangle holds a line shape there, which a
 * write of the fill does not recolour, so it is redrawn once.
 */
export function sceneFingerprint(scene: Scene): string {
  const sloped = scene.nodes.some(
    (n) => n.kind === "line" && segmentShape(n.x1, n.y1, n.x2, n.y2, n.strokeWidth, n.dash, true).kind === "bar",
  );
  const text = JSON.stringify([scene.width, scene.height, scene.nodes, ...(sloped ? ["slopedAsRect"] : [])]);
  let h = 0x811c9dc5;
  for (let i = 0; i < text.length; i++) {
    h ^= text.charCodeAt(i);
    // 16777619, as `Math.imul`, which keeps it in 32 bits on every host.
    h = Math.imul(h, 0x01000193);
  }
  return (h >>> 0).toString(36);
}

/**
 * The groups of shape properties an in-place write can set independently. These mirror `applyNodeInPlace`'s own
 * structure, so an applier that writes something this diff cannot describe would be visible.
 *
 *     box    left, top, width, height   (and, for text, the frame constants
 *                                        that only matter when geometry moves;
 *                                        for a line or an arrowhead, rotation too)
 *     fill   the interior               (rect, arrowhead)
 *     line   the outline                (rect; for a line its colour and weight)
 *     text   the string itself
 *     font   size, colour, bold, family (text only)
 *     align  horizontal and vertical    (text only)
 */
export type NodeChange = "box" | "fill" | "line" | "text" | "font" | "align";

/** Which shapes an in-place update would have to write to. */
export interface SceneUpdatePlan {
  /** Indices into `next.nodes`, ascending. Empty means nothing changed at all. */
  changed: number[];
  /**
   * For each entry of `changed`, in the same order, which groups actually differ. A changed text node would otherwise
   * be written with all of its ~20 host statements; the diff already knows which are stale.
   */
  parts: NodeChange[][];
}

/**
 * The plan for turning `prev` into `next` by writing to shapes that already exist, or `null` (redraw the chart) when
 * that cannot be done safely. Null is the answer to every question this function is not certain about, because the
 * fallback costs seconds and a wrong plan costs a chart:
 *
 * - **The frame must be identical.** A chart that changed size is re-laid-out and every node moves.
 * - **Same node count, same order, same kind and same name at every index.** The shape a plan writes to is found
 *   POSITIONALLY (the chart's anchor is node 0, its parts tag lists the rest in drawing order), so an index that
 *   means a different node in the two scenes writes a bar's geometry onto a label.
 * - **Every CHANGED node must be an updatable kind.** An unchanged wedge stays where it is; a changed one is redrawn
 *   whole.
 *
 * An empty `changed` is a real answer, not null: write the new config tag and touch no shapes.
 */
export function planSceneUpdate(prev: Scene, next: Scene, rotatable = true): SceneUpdatePlan | null {
  if (prev.width !== next.width || prev.height !== next.height) return null;
  if (prev.nodes.length !== next.nodes.length) return null;
  const changed: number[] = [];
  const parts: NodeChange[][] = [];
  for (let i = 0; i < next.nodes.length; i++) {
    const a = prev.nodes[i];
    const b = next.nodes[i];
    if (a.kind !== b.kind) return null;
    // A node with no name cannot be found on the slide, so a change to one is not applicable, but an unchanged one is
    // harmless.
    if (a.name !== b.name) return null;
    if (JSON.stringify(a) === JSON.stringify(b)) continue;
    if (!isUpdatableKind(b.kind)) return null;
    // A changed node has to be nameable to be written to.
    if (!b.name) return null;
    if (!canWriteOntoShape(a, b, rotatable)) return null;
    const groups = changedGroups(a, b);
    // A node that differs by JSON but names no group changed in a field the applier cannot write. Refuse the plan: an
    // empty `parts` entry would read as "write nothing" and drop the edit.
    if (!groups.length) return null;
    changed.push(i);
    parts.push(groups);
  }
  return { changed, parts };
}

/** Every property group a node of this kind has: what a rewrite of the WHOLE node writes. */
function allGroups(n: SceneNode): NodeChange[] {
  switch (n.kind) {
    case "rect":
      return ["box", "fill", "line"];
    case "text":
      return ["box", "text", "font", "align"];
    case "line":
      return ["box", "line"];
    case "arrowhead":
      return ["box", "fill"];
    default:
      return [];
  }
}

/**
 * The plan that rewrites EVERY writable node, for a chart a half-written update left at sizes neither scene draws.
 * Nothing is skipped on a diff: a node the new edit leaves alone may still sit at the stopped write's value, and one
 * written at the old edit's value is not the stored scene's. Null on every ground `planSceneUpdate` says no, because
 * a rewrite is only as safe as the mapping it writes through.
 */
export function fullWritePlan(prev: Scene, next: Scene, rotatable = true): SceneUpdatePlan | null {
  if (!planSceneUpdate(prev, next, rotatable)) return null;
  const changed: number[] = [];
  const parts: NodeChange[][] = [];
  next.nodes.forEach((b, i) => {
    if (!isUpdatableKind(b.kind) || !b.name) return;
    if (!canWriteOntoShape(prev.nodes[i], b, rotatable)) return;
    changed.push(i);
    parts.push(allGroups(b));
  });
  return changed.length ? { changed, parts } : null;
}

/**
 * Whether the shape that drew `a` can be turned into the one that draws `b` by writing properties. True for every
 * kind but a line and an arrowhead: the host shape must be of the same type before and after.
 */
function canWriteOntoShape(a: SceneNode, b: SceneNode, rotatable: boolean): boolean {
  if (a.kind === "line" && b.kind === "line") return segmentChangeInPlace(a, b, rotatable);
  // No rotation, no arrowhead was drawn at all (`addNode` returns nothing), so there is no shape to write to.
  if (b.kind === "arrowhead") return rotatable;
  return true;
}

/**
 * A line segment edit that leaves it the same KIND of host shape (`segmentShape`: connector, `lineInverse` preset or
 * rotated rectangle), with the same dash, on a host that rotates. A property write cannot turn one kind into another,
 * and the edits that would are ordinary (a value line reaching the baseline, a dashed diagonal flipping from rising
 * to falling); a rotated rectangle cannot carry a dash. A host that cannot rotate answers no: `segmentShape` would
 * put a diagonal on a connector there, and nothing here knows which kind was drawn.
 */
export function segmentChangeInPlace(a: LineNode, b: LineNode, rotatable: boolean): boolean {
  if (!rotatable) return false;
  const from = segmentShape(a.x1, a.y1, a.x2, a.y2, a.strokeWidth, a.dash, true);
  const to = segmentShape(b.x1, b.y1, b.x2, b.y2, b.strokeWidth, b.dash, true);
  return from.kind === to.kind && dashKind(a.dash) === dashKind(b.dash);
}

/** The groups that differ between two line segments of the same host shape kind. */
function lineGroups(a: LineNode, b: LineNode): NodeChange[] {
  const from = segmentShape(a.x1, a.y1, a.x2, a.y2, a.strokeWidth, a.dash, true);
  const to = segmentShape(b.x1, b.y1, b.x2, b.y2, b.strokeWidth, b.dash, true);
  const out: NodeChange[] = [];
  if (
    from.left !== to.left ||
    from.top !== to.top ||
    from.width !== to.width ||
    from.height !== to.height ||
    from.rotation !== to.rotation
  )
    out.push("box");
  // A rotated rectangle's weight is its height and is already in the box; a connector's is a line property of its own.
  const weight = (n: LineNode) => n.strokeWidth ?? 1;
  if (a.stroke !== b.stroke || (to.kind !== "bar" && weight(a) !== weight(b))) out.push("line");
  // A difference the host cannot see (a dash of other numbers but the same style, a weight under the half-point floor)
  // still has to name a group, or the node would read as unchanged. Rewriting the colour is idempotent.
  if (!out.length) out.push("line");
  return out;
}

/** The groups that differ between two arrowheads: where the triangle sits and turns, and its fill. */
function arrowheadGroups(a: ArrowheadNode, b: ArrowheadNode): NodeChange[] {
  const out: NodeChange[] = [];
  const from = arrowheadFrame(a.x, a.y, a.size, a.angle);
  const to = arrowheadFrame(b.x, b.y, b.size, b.angle);
  if (
    from.left !== to.left ||
    from.top !== to.top ||
    from.width !== to.width ||
    from.height !== to.height ||
    from.rotation !== to.rotation
  )
    out.push("box");
  if (a.fill !== b.fill) out.push("fill");
  return out;
}

/**
 * Which property groups differ between two versions of one node. Every field either belongs to a group or is compared
 * by `planSceneUpdate` first (`kind`, `name`), so a NEW node field returns no group for a node the differ says
 * changed, which `planSceneUpdate` turns into a redraw rather than a silent stale write.
 */
function changedGroups(a: SceneNode, b: SceneNode): NodeChange[] {
  if (a.kind === "line" && b.kind === "line") return lineGroups(a, b);
  if (a.kind === "arrowhead" && b.kind === "arrowhead") return arrowheadGroups(a, b);
  const out: NodeChange[] = [];
  const box = (x: SceneNode, y: SceneNode) =>
    (x as { x: number }).x !== (y as { x: number }).x ||
    (x as { y: number }).y !== (y as { y: number }).y ||
    (x as { w: number }).w !== (y as { w: number }).w ||
    (x as { h: number }).h !== (y as { h: number }).h;
  if (box(a, b)) out.push("box");
  if (b.kind === "rect" && a.kind === "rect") {
    if (a.fill !== b.fill) out.push("fill");
    if (a.stroke !== b.stroke || (a.strokeWidth ?? 0) !== (b.strokeWidth ?? 0)) out.push("line");
    return out;
  }
  if (b.kind === "text" && a.kind === "text") {
    if (a.text !== b.text) out.push("text");
    if (a.fontSize !== b.fontSize || a.color !== b.color || !!a.bold !== !!b.bold || a.fontFamily !== b.fontFamily)
      out.push("font");
    if (a.align !== b.align || a.valign !== b.valign) out.push("align");
  }
  return out;
}

/**
 * What a host read back from one shape. A field is absent when the host did not answer for it, which is never
 * evidence of anything (see `checkShapesAgainstScene`).
 */
export interface LiveShape {
  name?: string;
  width?: number;
  height?: number;
}

/** The first place the shapes on the slide and the scene they should be drawing part company. */
export interface ShapeMismatch {
  what: "name" | "size";
  /** Index into the scene's nodes, which is also the shape's place in the one-for-one mapping. */
  index: number;
  node: string | undefined;
  expected: string | [number, number];
  found: string | [number, number];
}

export interface ShapeCheck {
  /** Shapes whose NAME the host read back and that matched their node's. */
  names: number;
  /** Rect shapes whose SIZE the host read back and that matched. */
  sizes: number;
  /** The first disagreement, or null. */
  off: ShapeMismatch | null;
}

/**
 * How far a rect's live side may sit from the scene's before it counts as changed: the host rounds EMU, a person's
 * resize is far more.
 */
const SIZE_TOLERANCE = 1;

/** The floor `addNode` and `applyNodeInPlace` both put under a rect's sides. */
const MIN_RECT_SIDE = 0.2;

/**
 * The size an UNTURNED shape of this node is drawn at, or `null` for a node whose size is not compared: a text box
 * (autosize), and anything the host turns, whose `width`/`height` may be the box before or after the turn
 * (`rotation-keeps-the-unrotated-box` has never been answered). A rect, or a line drawn as a connector or `lineInverse`
 * preset, so a chart with no rect in it (a line chart) can still notice a hand resize.
 */
function unturnedSize(node: SceneNode): [number, number] | null {
  if (node.kind === "rect") return [Math.max(MIN_RECT_SIDE, node.w), Math.max(MIN_RECT_SIDE, node.h)];
  if (node.kind !== "line") return null;
  const seg = segmentShape(node.x1, node.y1, node.x2, node.y2, node.strokeWidth, node.dash, true);
  return seg.kind === "bar" ? null : [seg.width, seg.height];
}

/**
 * Do the shapes on the slide look like the scene the plan was diffed against? `planSceneUpdate` compares two scenes
 * and `sceneFingerprint` the stored config, but NEITHER LOOKS AT A SHAPE, and a person can reorder members (Bring to
 * Front), rename a bar, or resize the group while the member count survives. Two facts the host can be asked:
 *
 * - **name.** The fingerprint covers the names, so a matching one means the shape at index `i` was DRAWN under
 *   `nodes[i].name`. If it now carries ANOTHER NODE'S name, two shapes have traded places. A name this scene has no
 *   node for says nothing about order (the deck builder never names its shapes; a bar renamed in the Selection Pane
 *   is still where it was). Kinds that draw several shapes under suffixed names (`-f0`, `-edge`) are not compared.
 * - **size** (`sizes`), for rects and unrotated lines. A user resize scales every member, so writing the changed bars
 *   at the scene's size would leave them beside stretched neighbours. A text box is left out (its host-side height
 *   depends on an autosize setting that may not have landed). The caller asks for sizes only when it is about to
 *   write geometry: a retitle is right on a stretched chart and should not cost the person their resize.
 *
 * NARROW ON PURPOSE: a mismatch needs POSITIVE evidence (another node's name, or a size the host read back that is
 * wrong). `names` and `sizes` count what WAS compared, so "checked 24 and all agree" differs from "checked nothing",
 * which return the same `off: null`.
 */
export function checkShapesAgainstScene(prev: Scene, live: readonly LiveShape[], opts: { sizes: boolean }): ShapeCheck {
  const out: ShapeCheck = { names: 0, sizes: 0, off: null };
  const ours = new Set(prev.nodes.map((n) => n.name).filter(Boolean));
  const count = Math.min(prev.nodes.length, live.length);
  for (let i = 0; i < count; i++) {
    const node = prev.nodes[i];
    const shape = live[i];
    if (node.name && node.kind !== "wedge" && node.kind !== "polygon" && shape.name && ours.has(shape.name)) {
      if (shape.name !== node.name) {
        out.off = { what: "name", index: i, node: node.name, expected: node.name, found: shape.name };
        return out;
      }
      out.names++;
    }
    const side = opts.sizes ? unturnedSize(node) : null;
    if (side && Number.isFinite(shape.width) && Number.isFinite(shape.height)) {
      const want = side;
      const got: [number, number] = [shape.width as number, shape.height as number];
      if (Math.abs(got[0] - want[0]) > SIZE_TOLERANCE || Math.abs(got[1] - want[1]) > SIZE_TOLERANCE) {
        out.off = { what: "size", index: i, node: node.name, expected: want, found: got };
        return out;
      }
      out.sizes++;
    }
  }
  return out;
}

/**
 * The factors a person has stretched a chart by since it was drawn: how many times as wide and as tall its rects are
 * now, against the scene they were drawn from. `1` on an axis whose rects all still agree with the scene to within
 * `SIZE_TOLERANCE`, so a chart stretched in one direction reads `{ x: 1, y: 2 }`.
 */
export interface LiveScale {
  x: number;
  y: number;
  /** Rects whose size the host read back and that the factors were fitted to. */
  samples: number;
  /**
   * Whose size the factors were read off: absent means the members' (`liveScaleOfScene`), `"group"` the group's own
   * box (`groupScaleOfScene`).
   */
  via?: "group";
}

/** Fewer rects than this say nothing about the chart as a whole: one dragged bar is not a resized chart. */
const MIN_SCALE_SAMPLES = 2;

/** A rect smaller than this both ways (a line's marker) stays within `SIZE_TOLERANCE` when it is resized by a few percent, and says nothing. */
const TELLING_RECT_SIDE = 20;

/**
 * Factors beyond which a reading is a host that answered nonsense, not a person: the chart keeps the size its config
 * gives it.
 */
const MIN_LIVE_SCALE = 0.1;
const MAX_LIVE_SCALE = 10;

/**
 * How much a person has stretched a chart, read off the shapes the host reported on, or `null` when they have not or
 * the shapes cannot say. Resizing a group in PowerPoint scales every member about one corner, so the factor is one
 * number per axis. POSITIVE EVIDENCE ONLY, in three ways:
 *
 * - **The pairing has to be the real one.** A shape carrying another node's name (a child brought to the front) means
 *   no mapping, and the answer is `null`.
 * - **One factor per axis, and every rect has to agree with it** to within the same point. A person who dragged one bar
 *   has not resized the chart; fitting a factor to that would redraw it at a size nobody chose.
 * - **Silence is not evidence.** A rect whose size the host did not read is skipped; fewer than `MIN_SCALE_SAMPLES`
 *   read, or every rect agreeing with the scene, means `null`.
 *
 * A chart without a bar (a line, a pie) is read off the boxes of its texts, and so is any with `withTexts`, where every text has to
 * agree with the bars.
 *
 * The factor is the ratio of the SUMS of the sides, so a 0.2pt floor-sized bar is outvoted by a 300pt one; the per-rect
 * agreement test stops that from hiding an outlier.
 */
export function liveScaleOfScene(prev: Scene, live: readonly LiveShape[], withTexts = false): LiveScale | null {
  if (checkShapesAgainstScene(prev, live, { sizes: false }).off) return null;
  const want: [number, number][] = [];
  const got: [number, number][] = [];
  const texts = withTexts || !prev.nodes.some((n) => n.kind === "rect" && Math.max(n.w, n.h) >= TELLING_RECT_SIDE);
  for (let i = 0; i < Math.min(prev.nodes.length, live.length); i++) {
    const node = prev.nodes[i];
    const { width, height } = live[i];
    if (node.kind !== "rect" && !(texts && node.kind === "text")) continue;
    const floor = node.kind === "rect" ? MIN_RECT_SIDE : MIN_TEXT_SIDE;
    if (!Number.isFinite(width) || !Number.isFinite(height)) continue;
    want.push([Math.max(floor, node.w), Math.max(floor, node.h)]);
    got.push([width as number, height as number]);
  }
  if (want.length < MIN_SCALE_SAMPLES) return null;
  const axis = (k: 0 | 1): number | null => {
    if (want.every((w, i) => Math.abs(got[i][k] - w[k]) <= SIZE_TOLERANCE)) return 1;
    const sum = (rows: [number, number][]) => rows.reduce((total, r) => total + r[k], 0);
    const factor = sum(got) / sum(want);
    if (!(factor >= MIN_LIVE_SCALE && factor <= MAX_LIVE_SCALE)) return null;
    return want.every((w, i) => Math.abs(got[i][k] - w[k] * factor) <= SIZE_TOLERANCE) ? factor : null;
  };
  const x = axis(0);
  const y = axis(1);
  if (x === null || y === null || (x === 1 && y === 1)) return null;
  return { x, y, samples: want.length };
}

/**
 * How much a person has stretched a chart AN EARLIER VERSION DREW ANOTHER WAY, or `null` when its title cannot say. Today's layout of
 * the stored settings is not what was drawn, so its bars and labels fit no one factor. Two sizes do not depend on the layout: a title
 * is as wide as the chart, and a text's box is as tall as its type. So the title gives both factors, and:
 *
 * - every other text has to have the title's height factor;
 * - the widths of all the other parts together have to be nearer to the title's factor than to 1, or only the title was dragged;
 * - a factor inside the noise band of `groupScaleOfScene` is 1.
 */
export function titleScaleOfScene(prev: Scene, live: readonly LiveShape[]): LiveScale | null {
  const at = prev.nodes.findIndex((n) => n.kind === "text" && n.name === "title");
  const title = prev.nodes[at];
  if (title?.kind !== "text" || !live[at]) return null;
  const axis = (got: number | undefined, want: number): number | null => {
    if (!Number.isFinite(got) || !(want > 0)) return null;
    const factor = (got as number) / want;
    if (Math.abs(factor - 1) <= GROUP_NOISE_RATIO) return 1;
    return factor >= MIN_GROUP_SCALE && factor <= MAX_GROUP_SCALE ? factor : null;
  };
  const x = axis(live[at].width, title.w);
  const y = axis(live[at].height, Math.max(MIN_TEXT_SIDE, title.h));
  if (x === null || y === null || (x === 1 && y === 1)) return null;
  let samples = 0;
  let [got, want] = [0, 0];
  for (let i = 0; i < Math.min(prev.nodes.length, live.length); i++) {
    const node = prev.nodes[i];
    const { width, height } = live[i];
    if (i === at || (node.kind !== "text" && node.kind !== "rect")) continue;
    if (!Number.isFinite(width) || !Number.isFinite(height)) continue;
    if (node.kind === "text" && Math.abs((height as number) - Math.max(MIN_TEXT_SIDE, node.h) * y) > SIZE_TOLERANCE)
      return null;
    samples++;
    got += width as number;
    want += node.w;
  }
  if (samples < MIN_SCALE_SAMPLES || !(got > 0 && want > 0)) return null;
  const others = Math.log(got / want);
  if (x !== 1 && Math.abs(others - Math.log(x)) >= Math.abs(others)) return null;
  return { x, y, samples };
}

/**
 * Whether the sizes on the slide are what a HALF-WRITTEN chart looks like and not a person's resize, with the reason
 * either way. A resize scales EVERY member by one factor per axis (`liveScaleOfScene`), and nothing else a person
 * does to a chart by hand does that. So: the names and order already match (the caller checked), the sizes disagree
 * with the stored scene, and NO single factor per axis fits the rects the host reported. The repair is the full
 * rewrite, every node in place.
 *
 * The group's own box and the members the update does not change are deliberately NOT consulted: on a live chart with
 * a CAGR arrow the engine could not measure them, and declining sent the chart to the redraw that stalls on this
 * host. A hand-edited bar fits no single factor either, so it is rewritten with the rest; a uniform resize still fits
 * one and is redrawn at the kept size; fewer than `MIN_SCALE_SAMPLES` rects read is no evidence and is declined.
 */
export function sizesOfAHalfWrite(
  prev: Scene,
  live: readonly LiveShape[],
): { half: true } | { half: false; why: string } {
  const count = Math.min(prev.nodes.length, live.length);
  let off = 0;
  let rects = 0;
  for (let i = 0; i < count; i++) {
    const want = unturnedSize(prev.nodes[i]);
    const { width, height } = live[i];
    if (!want || !Number.isFinite(width) || !Number.isFinite(height)) continue;
    if (prev.nodes[i].kind === "rect") rects++;
    if (
      Math.abs((width as number) - want[0]) > SIZE_TOLERANCE ||
      Math.abs((height as number) - want[1]) > SIZE_TOLERANCE
    )
      off++;
  }
  if (!off) return { half: false, why: "no member's size disagrees with the stored scene" };
  if (rects < MIN_SCALE_SAMPLES)
    return { half: false, why: "the host reported the size of too few rects to tell a write from a resize" };
  if (liveScaleOfScene(prev, live))
    return { half: false, why: "one factor per axis fits every rect, which is a resize" };
  return { half: true };
}

/**
 * How many members the host reported BOTH sides of, whatever each is drawn as. Zero is a host whose members said
 * nothing about size (the case `groupScaleOfScene` exists for), a different fact from "every rect agreed with the
 * scene", which both `liveScaleOfScene` and `checkShapesAgainstScene` report as null. Every member counts, not only
 * rects: whether a host answers a size is a property of the host, not of the node kind.
 */
export function memberSizesRead(live: readonly LiveShape[]): number {
  return live.filter((shape) => Number.isFinite(shape.width) && Number.isFinite(shape.height)).length;
}

/** A shape's size as the host gave it; absent when it did not. */
export interface LiveBox {
  width?: number;
  height?: number;
}

/** How big a drawn chart's shapes are, taken together. */
export interface DrawnExtent {
  width: number;
  height: number;
}

/**
 * The floors `addNode`, `addText` and `addSegment` put under a side; `MIN_RECT_SIDE` is the rect's, ellipse's,
 * chevron's and symbol's.
 */
const MIN_TEXT_SIDE = 4;
const MIN_LINE_SIDE = 0.5;

/**
 * The frame one node becomes on the slide, as [left, top, right, bottom] in scene points, or `null` for a node drawn
 * as something the host ROTATES (a diagonal line, a wedge, an arrowhead). The group the host builds around those is
 * framed on the box before or after the turn (`rotation-keeps-the-unrotated-box` has never been answered), so those
 * nodes make the whole scene's extent unknown. A line that is horizontal, vertical or dashed is an unrotated
 * `addLine` in its bounding box.
 *
 * The floor constants are copied from the adders; `test/scene-drawn-extent.test.ts` draws every sample kind and the
 * showcase on the fake host and requires this to equal the box the group reports.
 */
function drawnFrame(n: SceneNode): [number, number, number, number] | null {
  const at = nodeCorner(n);
  if (!at) return null;
  const box = (w: number, h: number, floor = MIN_RECT_SIDE): [number, number, number, number] => [
    at[0],
    at[1],
    at[0] + Math.max(floor, w),
    at[1] + Math.max(floor, h),
  ];
  switch (n.kind) {
    case "rect":
    case "chevron":
      return box(n.w, n.h);
    case "ellipse":
      return box(n.rx * 2, n.ry * 2);
    case "symbol":
      return box(n.size * 2, n.size * 2);
    case "text":
      return box(n.w, n.h, MIN_TEXT_SIDE);
    case "line": {
      const w = Math.abs(n.x2 - n.x1);
      const h = Math.abs(n.y2 - n.y1);
      if (w >= MIN_LINE_SIDE && h >= MIN_LINE_SIDE && dashKind(n.dash) === "none") return null;
      return box(w, h, MIN_LINE_SIDE);
    }
    default:
      return null;
  }
}

/**
 * Where a node's frame starts, [left, top] in scene points, for EVERY kind the deck builder draws, or `null` for one
 * it draws nothing for. The one place a node's corner is decided (`drawnFrame` and `sceneInkOffset` use it). A node
 * the host TURNS has a corner here although it has no frame in `drawnFrame`, because the deck builder frames it
 * unturned and `boundsOf` in `ooxml.ts` reads only that frame.
 */
export function nodeCorner(n: SceneNode, rotatable = true): [number, number] | null {
  switch (n.kind) {
    case "rect":
    case "chevron":
    case "text":
      return [n.x, n.y];
    case "ellipse":
      return [n.cx - n.rx, n.cy - n.ry];
    case "symbol":
      return [n.cx - n.size, n.cy - n.size];
    case "line": {
      // A sloped solid line is a turned bar, and both the file and the host frame it unturned.
      const seg = segmentShape(n.x1, n.y1, n.x2, n.y2, n.strokeWidth, n.dash, rotatable);
      return seg.kind === "bar" ? [seg.left, seg.top] : [Math.min(n.x1, n.x2), Math.min(n.y1, n.y2)];
    }
    case "polygon":
      // Fewer than two points is a polygon the deck builder does not write.
      if (!Array.isArray(n.points) || n.points.length < 2) return null;
      return [minOf(n.points.map((p) => p.x)), minOf(n.points.map((p) => p.y))];
    case "wedge":
      return [n.cx - n.r, n.cy - n.r];
    case "arrowhead": {
      const box = arrowheadBox(n.x, n.y, n.size, n.angle);
      return [box.left, box.top];
    }
    default:
      return null;
  }
}

/**
 * Where the group the DECK BUILDER frames on this scene begins, measured from the frame origin the scene is drawn at:
 * the first ink, `null` for a scene it draws nothing for. It can be positive or negative on either axis (a titled
 * mekko starts before the frame, an untitled clustered chart 42pt down). `POWERCHART_ORIGIN` records the frame origin
 * and the group's own corner; a reader that has only the first adds this to it. That only holds for the engine that
 * drew the group (see `withTrueAnchor`).
 *
 * Unlike `sceneDrawnExtent` this answers for every kind, because a FILE's group is the deck builder's and it frames
 * every node unturned (`nodeCorner`; `rotatable` false only for a host that cannot turn a shape, which draws a sloped
 * line as a connector). Only a node's own corner reaches it, never a floor on its far side.
 * `test/fix-v4-legacy-origin-anchor.test.ts` requires it to agree with the corner of the group `buildDeckBase64`
 * really made.
 */
export function sceneInkOffset(scene: Scene, rotatable = true): { x: number; y: number } | null {
  let x = Infinity;
  let y = Infinity;
  for (const node of scene.nodes) {
    const at = nodeCorner(node, rotatable);
    if (!at) continue;
    x = Math.min(x, at[0]);
    y = Math.min(y, at[1]);
  }
  return Number.isFinite(x) && Number.isFinite(y) ? { x, y } : null;
}

/**
 * The size of the box the host's group takes around this scene's shapes, or `null` when it cannot be known from the
 * scene alone: the union of the members' frames, as `boundsOf` in `src/render/ooxml.ts` and the fake host's
 * `addGroup` compute it, here over the nodes so the update path does not need a zip library.
 *
 * Compared against the real host's group boxes, sizes matched to the hundredth of a point for clustered and waffle
 * charts (the host neither auto-sizes a text box nor widens the group by a stroke there). Every other kind rests on the
 * fake host alone, which is why `groupScaleOfScene` stays quiet inside a margin.
 */
export function sceneDrawnExtent(scene: Scene): DrawnExtent | null {
  let left = Infinity;
  let top = Infinity;
  let right = -Infinity;
  let bottom = -Infinity;
  for (const node of scene.nodes) {
    const frame = drawnFrame(node);
    if (!frame) return null;
    left = Math.min(left, frame[0]);
    top = Math.min(top, frame[1]);
    right = Math.max(right, frame[2]);
    bottom = Math.max(bottom, frame[3]);
  }
  return right > left && bottom > top ? { width: right - left, height: bottom - top } : null;
}

/**
 * The group's size against the size the scene would draw it at. `ratio` is live over drawn, per axis, and present
 * whenever both are known, including 1 for an untouched chart (a trace shows how far the instrument is from a perfect
 * reading). `groupScaleOfScene` decides whether a ratio is a person.
 */
export function measureGroup(
  prev: Scene,
  group: LiveBox,
): { drawn: DrawnExtent | null; ratio: { x: number; y: number } | null } {
  const drawn = sceneDrawnExtent(prev);
  const ok = Number.isFinite(group.width) && Number.isFinite(group.height);
  if (!drawn || !ok) return { drawn, ratio: null };
  return { drawn, ratio: { x: (group.width as number) / drawn.width, y: (group.height as number) / drawn.height } };
}

/**
 * How far the live group may sit from the drawn one before it is a person and not the host: the larger of 5pt and 5%
 * of that side. Sized to what a wrong answer COSTS rather than to seen noise (the host's box agreed to the digit): a
 * reading outside it redraws the chart at a new size that is written into its config. A resize under 5% is left to
 * the half-stretched write.
 */
const GROUP_NOISE_RATIO = 0.05;
const GROUP_NOISE_POINTS = 5;

/** A side shorter than this says nothing: 5pt of 20 is a quarter. */
const MIN_GROUP_SIDE = 40;

/** The factors a group box can be believed to have been dragged to: 4x either way. */
const MIN_GROUP_SCALE = 0.25;
const MAX_GROUP_SCALE = 4;

/**
 * How much a person has stretched a chart, read off the GROUP's own box, for a host that will not say how big the
 * group's members are (it answers a member's id and nothing else). Resizing a group scales its box by the factor it
 * scales every member.
 *
 * WEAKER EVIDENCE, AND TREATED AS WEAKER:
 *
 * - **It cannot tell a resize from a dragged member** (moving one bar moves the box too). So the caller consults it
 *   ONLY when no member of any kind gave a size (`memberSizesRead` is zero); otherwise the box is only traced.
 * - **A scene with a rotated node has no known box** (`sceneDrawnExtent`) and answers `null`.
 * - **Inside the noise band an axis reads exactly 1**, so a chart stretched one way reads `{ x: 1.5, y: 1 }`, a chart
 *   inside it on both reads `null`, and so does a factor beyond 4x either way.
 *
 * `samples` is 0 because no member size was read; `via` says whose box it was.
 */
export function groupScaleOfScene(prev: Scene, group: LiveBox): LiveScale | null {
  const { drawn, ratio } = measureGroup(prev, group);
  if (!drawn || !ratio) return null;
  const axis = (live: number, want: number): number | null => {
    if (want < MIN_GROUP_SIDE || Math.abs(live - want) <= Math.max(GROUP_NOISE_POINTS, GROUP_NOISE_RATIO * want))
      return 1;
    const factor = live / want;
    return factor >= MIN_GROUP_SCALE && factor <= MAX_GROUP_SCALE ? factor : null;
  };
  const x = axis(group.width as number, drawn.width);
  const y = axis(group.height as number, drawn.height);
  if (x === null || y === null || (x === 1 && y === 1)) return null;
  return { x, y, samples: 0, via: "group" };
}
