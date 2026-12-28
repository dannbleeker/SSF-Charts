/**
 * Does a parts list sit where ITS ANCHOR's chart would? Evidence an update already holds without a sync.
 *
 * A chart from an old build has no owner tags, and its parts list is a bare list of ids. A Ctrl+D copy carries the original's
 * list verbatim, so the copy's update would delete the ORIGINAL's old shapes and leave the copy's own, with nothing said. The
 * listed parts' boxes are already loaded (`queuePartReads`) and the old config is on the anchor, so the old scene can be rebuilt
 * and a part of this chart sits at `anchor + (node.xy - node0.xy)`. A list that belongs to another chart sits off that spot by
 * the same shift on every part.
 *
 * Positive evidence only, as in `checkShapesAgainstScene`:
 *   - the rebuilt scene must be the one on the slide: at least MIN_PROOF listed shapes, found by a name unique in the scene and
 *     in the list, have the size the scene gives them (a rect's width and height, a text's width) within a point, and NONE
 *     disagrees. A chart the user resized fails the proof and says nothing;
 *   - at least MIN_SAMPLES of them must have a position to compare, NONE may sit where this anchor's chart would draw it, and they
 *     must all be off by the SAME shift. A chart dragged whole keeps every relative offset and all fit; parts the user nudged are
 *     off by different amounts, and the rest fit.
 * Anything less says nothing, and the update goes on as it did.
 *
 * A chart whose ANCHOR alone was dragged away is indistinguishable from a copy by geometry and is read as one: the update redraws
 * and says its old shapes may still be on the slide, rather than deleting shapes nobody can vouch for. The anchor's own binding
 * (`anchor-binding.ts`, `judgeList`) tells them apart: it was taken at an earlier proven touch of the original and names no copy.
 * With it, the update deletes the parts the scene vouches for one for one (`provenByPlace`) and leaves the rest.
 *
 * A listed id can also be a STRANGER's: a paste into another deck gives a chart's shapes new ids, and the ids its list names may belong
 * to shapes already there. `strangersIn` leaves out what the scene does not vouch for, see there.
 *
 * Cost: one `buildStoredScene` under the scene budget and one look at each node and each part, only for a chart no part of which carries an owner tag. A chart too big to
 * rebuild, or a config that will not parse, says nothing.
 */
import type { Scene, SceneNode } from "../core/scene";
import { sceneFingerprint } from "../core/scene-diff";
import type { ChartConfig } from "../core/types";
import { appendTo, maxOf, minOf } from "../core/agg";
import { trace } from "../core/trace";
import { configTagValue } from "./chart-tags";
import { cornerInScene, frameOriginAt, type Frame } from "./frame-origin";
import { isLive, loadedValue } from "./office-proxy-read";
import { storedFingerprint } from "./scene-tags";
import type { EditTarget } from "./render-types";
import { anchorIsBoundHere } from "./anchor-binding";
import { buildStoredScene } from "./scene-limit";

const MIN_PROOF = 3;
const MIN_SAMPLES = 3;
const FIT_TOLERANCE = 1.5;
const SIZE_TOLERANCE = 1;

type Boxed = Extract<SceneNode, { kind: "rect" | "text" }>;
const boxed = (n: SceneNode): n is Boxed => n.kind === "rect" || n.kind === "text";

const read = (s: PowerPoint.Shape, k: "left" | "top" | "width" | "height"): number | undefined => {
  const v = loadedValue(() => s[k]);
  return typeof v === "number" && Number.isFinite(v) ? v : undefined;
};

/**
 * Whether the listed shapes prove the list is not the one the old config on `anchor` was drawn with, and WHICH listed positions
 * did the proving: parts whose name is unique and whose size is the scene's, all one shift away from where this anchor would draw
 * them. Any other part is one the evidence says nothing about (a stranger on a reused id, a part the user changed).
 */
function listOffItsAnchor(
  config: ChartConfig,
  anchor: PowerPoint.Shape,
  shapes: readonly (PowerPoint.Shape | undefined)[],
): { off: boolean; proven: number[] } {
  const none = { off: false, proven: [] as number[] };
  const scene = buildStoredScene(config);
  const n0 = scene.nodes[0];
  const aLeft = read(anchor, "left");
  const aTop = read(anchor, "top");
  if (!n0 || !boxed(n0) || aLeft === undefined || aTop === undefined || !n0.name) return none;
  if (loadedValue(() => anchor.name) !== n0.name) return none;
  const inScene = new Map<string, number>();
  for (const n of scene.nodes) if (n.name) inScene.set(n.name, (inScene.get(n.name) ?? 0) + 1);
  const byName = new Map<string, PowerPoint.Shape[]>();
  const place = new Map<PowerPoint.Shape, number>();
  shapes.forEach((s, k) => {
    const nm = s && loadedValue(() => s.name);
    if (s && nm) appendTo(byName, nm, s);
    if (s) place.set(s, k);
  });
  const proven: number[] = [];
  let proof = 0;
  let seen = 0;
  let fit = 0;
  const off = { dx: [] as number[], dy: [] as number[] };
  for (const n of scene.nodes.slice(1)) {
    if (!boxed(n) || !n.name || inScene.get(n.name) !== 1) continue;
    const hits = byName.get(n.name);
    if (hits?.length !== 1) continue;
    const s = hits[0];
    const w = read(s, "width");
    const h = read(s, "height");
    if (n.kind === "rect") {
      if (w === undefined || h === undefined) continue;
      if (Math.abs(w - Math.max(0.2, n.w)) > SIZE_TOLERANCE || Math.abs(h - Math.max(0.2, n.h)) > SIZE_TOLERANCE)
        return none;
    } else {
      if (w === undefined) continue;
      if (Math.abs(w - n.w) > SIZE_TOLERANCE) return none;
    }
    proof++;
    proven.push(place.get(s)!);
    const left = read(s, "left");
    const top = read(s, "top");
    if (left === undefined || top === undefined) continue;
    seen++;
    const dx = left - aLeft - (n.x - n0.x);
    const dy = top - aTop - (n.y - n0.y);
    if (Math.abs(dx) <= FIT_TOLERANCE && Math.abs(dy) <= FIT_TOLERANCE) fit++;
    off.dx.push(dx);
    off.dy.push(dy);
  }
  const spread = (v: number[]) => maxOf(v) - minOf(v);
  const off_ =
    proof >= MIN_PROOF &&
    seen >= MIN_SAMPLES &&
    fit === 0 &&
    spread(off.dx) <= FIT_TOLERANCE &&
    spread(off.dy) <= FIT_TOLERANCE;
  if (!off_) return none;
  const shift = { dx: off.dx[0], dy: off.dy[0], x0: n0.x, y0: n0.y, left: aLeft, top: aTop };
  return { off: true, proven: scene.nodes.length === shapes.length + 1 ? provenByPlace(scene, shapes, shift) : proven };
}

/** Where one anchor-relative shift puts a part: the anchor's corner, plus the node's offset from node 0, plus the shift. */
interface Shift {
  dx: number;
  dy: number;
  x0: number;
  y0: number;
  left: number;
  top: number;
}

/**
 * The listed parts the scene vouches for one for one (the list is the scene's nodes after the anchor, in drawing order, as an
 * in-place update maps them): the shape has the node's name, a rect or text has the node's size, and its corner is one shift off
 * where this anchor would put it. A node that is not a box (a wedge, a line) is vouched by its name and place in the list alone;
 * whoever deletes it still requires an engine-style name (`drawnByEngine`). A part that does not match is left.
 */
function provenByPlace(
  scene: { nodes: SceneNode[] },
  shapes: readonly (PowerPoint.Shape | undefined)[],
  shift: Shift,
): number[] {
  const at: number[] = [];
  shapes.forEach((sh, k) => {
    const n = scene.nodes[k + 1];
    if (!sh || !n?.name || loadedValue(() => sh.name) !== n.name) return;
    if (boxed(n)) {
      const [w, h] = [read(sh, "width"), read(sh, "height")];
      const [l, t] = [read(sh, "left"), read(sh, "top")];
      if (w === undefined || l === undefined || t === undefined) return;
      if (n.kind === "rect" && (h === undefined || Math.abs(h - Math.max(0.2, n.h)) > SIZE_TOLERANCE)) return;
      if (Math.abs(w - (n.kind === "rect" ? Math.max(0.2, n.w) : n.w)) > SIZE_TOLERANCE) return;
      const dx = l - shift.left - (n.x - shift.x0);
      const dy = t - shift.top - (n.y - shift.y0);
      if (Math.abs(dx - shift.dx) > FIT_TOLERANCE || Math.abs(dy - shift.dy) > FIT_TOLERANCE) return;
    }
    at.push(k);
  });
  return at;
}

/** How far from its place a part moved by hand is still known for the chart's. */
const HAND_MOVED = 40;

/** How far past its frame a part of a chart may stand: a label or an arrow head at the edge. */
const FRAME_SLACK = 12;

/**
 * Whether a shape is where a chart of this scene, with its frame at `frame`, has a shape of that name. A rect or a text must have the
 * size and the place of one of the scene's nodes of its name; any other shape (a line, a wedge) has no box the scene can tell, and
 * must be inside the frame. `slack` is how far off its place it may be. `named` is the scene's nodes by name, sorted once for all the
 * parts: a prepared deck sets both the parts and the nodes, and a search of the nodes for each part took minutes.
 */
function standsInScene(
  scene: Scene,
  named: ReadonlyMap<string | undefined, SceneNode[]>,
  frame: Frame,
  shape: PowerPoint.Shape,
  slack: number,
): boolean {
  const [left, top] = [read(shape, "left"), read(shape, "top")];
  const [w, h] = [read(shape, "width"), read(shape, "height")];
  if (left === undefined || top === undefined || w === undefined) return false;
  const name = loadedValue(() => shape.name);
  const x = left - frame.left;
  const y = top - frame.top;
  const near = (a: number, b: number) => Math.abs(a - b) <= slack;
  const nodes = named.get(name) ?? [];
  if (!nodes.length || !nodes.every(boxed)) {
    const into = (at: number, size: number) => at >= -FRAME_SLACK && at <= size + FRAME_SLACK;
    return into(x, scene.width) && into(x + w, scene.width) && into(y, scene.height);
  }
  return nodes.filter(boxed).some((n) => {
    const wide = n.kind === "rect" ? Math.max(0.2, n.w) : n.w;
    const high = n.kind === "text" || (h !== undefined && Math.abs(h - Math.max(0.2, n.h)) <= SIZE_TOLERANCE);
    return high && Math.abs(w - wide) <= SIZE_TOLERANCE && near(x, n.x) && near(y, n.y);
  });
}

/**
 * The listed parts with no owner tag that are not to be deleted, by position in the list.
 *
 * A chart whose anchor holds a draw nonce tags every part it draws, so a part without an owner is one whose tag the host refused, or
 * a stranger on a reused id. Only one that stands where the chart draws it is the chart's.
 * A chart with no nonce never had owners, and its parts may have been moved by hand: the list is refused only when the scene is the
 * one on the slide (its fingerprint), the anchor has the scene's size (nobody resized the chart), and NOT ONE of the rects and texts
 * has the size and is near the place the scene gives it.
 */
function strangersIn(
  entry: ListedAnchor,
  shapes: readonly (PowerPoint.Shape | undefined)[],
  open: readonly number[],
): number[] {
  const nonce = loadedValue(() => entry.wasDraw?.isNullObject) === false;
  const cfg = entry.wasConfig && configTagValue(entry.wasConfig);
  const [left, top] = [read(entry.old, "left"), read(entry.old, "top")];
  const drawn = storedFingerprint(entry.wasScene);
  if (!cfg || left === undefined || top === undefined || (!nonce && !drawn)) return nonce ? [...open] : [];
  const scene = buildStoredScene(JSON.parse(cfg) as ChartConfig);
  const n0 = scene.nodes[0];
  const target = entry.it.target as EditTarget;
  // With no origin on record the anchor says where the frame is.
  const corner = (!target.origin && cornerInScene(scene, entry.old)) || { x: 0, y: 0 };
  const at = frameOriginAt(target, { left, top });
  const frame = { left: at.left - corner.x, top: at.top - corner.y };
  const named = new Map<string | undefined, SceneNode[]>();
  for (const n of scene.nodes) {
    const same = named.get(n.name);
    if (same) same.push(n);
    else named.set(n.name, [n]);
  }
  const slack = nonce ? FIT_TOLERANCE : HAND_MOVED;
  const stands = (k: number) => standsInScene(scene, named, frame, shapes[k]!, slack);
  if (nonce) return open.filter((k) => !stands(k));
  const w = read(entry.old, "width");
  const whole = !!n0 && boxed(n0) && w !== undefined && Math.abs(w - n0.w) <= SIZE_TOLERANCE;
  if (!whole || sceneFingerprint(scene) !== drawn) return [];
  const names = new Set(scene.nodes.filter(boxed).map((n) => n.name));
  const isBox = (k: number) => names.has(loadedValue(() => shapes[k]!.name) as string);
  const boxes = open.filter(isBox);
  return boxes.length >= MIN_SAMPLES && !boxes.some(stands) ? [...open] : [];
}

/** What the update already knows of one entry's parts list: the anchor, and its old config tag, as the resolve sync loaded them. */
interface ListedAnchor {
  old: PowerPoint.Shape;
  wasConfig: PowerPoint.Tag | undefined;
  /** The anchor's draw nonce, asked for by key or by value. */
  wasDraw?: PowerPoint.Tag | undefined;
  /** The fingerprint of the scene on the slide; its text may not have been asked for. */
  wasScene?: PowerPoint.Tag | undefined;
  it: { target: { partIds?: string[] } };
}

/** The same evidence, with the positions in the list that supplied it (empty unless the list is off). Never throws. */
function listFitProof(
  entry: ListedAnchor,
  parts: readonly PowerPoint.Shape[],
  listed: readonly (PowerPoint.Shape | undefined)[],
  verdict: { foreign: boolean; owned?: ReadonlySet<string>; leave?: ReadonlySet<string> },
): { off: boolean; proven: number[] } {
  const ids = entry.it.target.partIds ?? [];
  const none = { off: false, proven: [] as number[] };
  if (!ids.length || verdict.foreign || verdict.owned?.size || (verdict.leave?.size ?? 0) >= ids.length) return none;
  if (!isLive(entry.old)) return none;
  try {
    const cfg = entry.wasConfig && configTagValue(entry.wasConfig);
    const shapes = parts.map((p, k) => (isLive(p) ? p : listed[k]));
    return cfg ? listOffItsAnchor(JSON.parse(cfg) as ChartConfig, entry.old, shapes) : none;
  } catch {
    return none;
  }
}

/**
 * True when the listed parts show the whole list is another chart's. Asked only of a chart none of whose parts is ruled in by
 * an owner tag (`owned`) and some of whose parts are not already ruled out (`leave`, or the whole list `foreign`). Never throws:
 * no answer is "no evidence".
 */
export function listIsNotThisAnchors(
  entry: ListedAnchor,
  parts: readonly PowerPoint.Shape[],
  listed: readonly (PowerPoint.Shape | undefined)[],
  verdict: { foreign: boolean; owned?: ReadonlySet<string>; leave?: ReadonlySet<string> },
): boolean {
  const ids = entry.it.target.partIds ?? [];
  if (!listFitProof(entry, parts, listed, verdict).off) return false;
  trace("update", "the listed parts do not sit where this anchor's chart would draw them: not this chart's list", {
    parts: ids.length,
  });
  return true;
}

/** What an update decides about one chart's parts list. */
export interface ListJudgment {
  /** The list is another chart's (a Ctrl+D copy of this one), or cannot be told from one: none of it is this chart's to delete. */
  notMine: boolean;
  /**
   * The anchor was dragged away from its own parts and its own binding says it is the original: the positions in the list whose name,
   * size and shift prove them this chart's. Only those are this chart's to delete; the rest of the list stays.
   */
  draggedHome?: number[];
  /** Listed ids whose shapes have no owner tag and are not proven this chart's (`strangersIn`): left on the slide. */
  strangers?: Set<string>;
}

/** The ids `strangersIn` finds, of the parts nothing has ruled in or out yet. Never throws: a chart that cannot be rebuilt says nothing. */
function strangerIds(
  entry: ListedAnchor,
  parts: readonly PowerPoint.Shape[],
  listed: readonly (PowerPoint.Shape | undefined)[],
  verdict: { foreign: boolean; owned?: ReadonlySet<string>; leave?: ReadonlySet<string> },
): Set<string> | undefined {
  const ids = entry.it.target.partIds ?? [];
  if (verdict.foreign || !isLive(entry.old)) return undefined;
  const shapes = parts.map((p, k) => (isLive(p) ? p : listed[k]));
  const open = ids
    .map((_, k) => k)
    .filter((k) => shapes[k] && !verdict.owned?.has(ids[k]) && !verdict.leave?.has(ids[k]));
  if (!open.length) return undefined;
  try {
    const found = strangersIn(entry, shapes, open);
    if (!found.length) return undefined;
    trace("update", "listed shapes with no owner do not stand where this chart drew its parts: left alone", {
      strangers: found.length,
      listed: ids.length,
    });
    return new Set(found.map((k) => ids[k]));
  } catch {
    return undefined;
  }
}

/**
 * `listIsNotThisAnchors`, and when the answer is yes one more question: is this anchor provably the ORIGINAL, whose anchor alone
 * was dragged, and not a copy whose list names the original's shapes? Geometry cannot say; the anchor's own binding can (it names
 * the original's shape id and slide id, which a copy or another slide's twin does not share; `anchor-binding.ts`). Asked of the
 * host only then, in one short sync that never costs an error. A list another chart names, a list with an owner tag on some part,
 * and a chart with no binding are not helped by this: the list stays "not this chart's".
 */
export async function judgeList(
  entry: ListedAnchor,
  parts: readonly PowerPoint.Shape[],
  listed: readonly (PowerPoint.Shape | undefined)[],
  verdict: {
    foreign: boolean;
    owned?: ReadonlySet<string>;
    leave?: ReadonlySet<string>;
    another?: ReadonlySet<string>;
  },
): Promise<ListJudgment> {
  const fit = listFitProof(entry, parts, listed, verdict);
  if (!fit.off) return { notMine: false, strangers: strangerIds(entry, parts, listed, verdict) };
  const t = entry.it.target as { slideId?: string; shapeId?: string; nonce?: string; partIds?: string[] };
  const named = !verdict.another?.size && !!t.slideId && !!t.shapeId;
  if (named && (await anchorIsBoundHere({ slideId: t.slideId!, shapeId: t.shapeId!, nonce: t.nonce }))) {
    trace("update", "the anchor's own binding names it: the chart was dragged away from its parts, they are its own", {
      proven: fit.proven.length,
      listed: t.partIds?.length ?? 0,
    });
    return { notMine: false, draggedHome: fit.proven };
  }
  trace("update", "the listed parts do not sit where this anchor's chart would draw them: not this chart's list", {
    parts: t.partIds?.length ?? 0,
  });
  return { notMine: true };
}
