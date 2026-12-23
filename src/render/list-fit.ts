/**
 * Does a parts list sit where ITS ANCHOR's chart would? Evidence an update already holds without a sync.
 *
 * A chart from an old build has no owner tags, and the parts list is a bare list of ids with no anchor id in it. A
 * Ctrl+D copy of such a chart carries the original's list verbatim, so the copy's update would delete the ORIGINAL's old
 * shapes and leave the copy's own, with nothing said. Nothing in the list says whose it is, but the listed parts' boxes
 * are already loaded (`queuePartReads`: name, left, top, width, height) and the old config is on the anchor: the old
 * scene can be rebuilt, and a part of the chart sits at `anchor + (node.xy - node0.xy)`. A list that belongs to another
 * chart, read under this anchor, sits off that spot by the same shift on every part.
 *
 * POSITIVE EVIDENCE ONLY, the discipline of `checkShapesAgainstScene`:
 *   - the rebuilt scene must be the one that is on the slide: at least MIN_PROOF listed shapes, found by a name that is
 *     unique in the scene and in the list, have the size the scene gives them (a rect's width and height, a text's
 *     width) within a point, and NONE disagrees. A chart the user resized fails the proof and says nothing;
 *   - at least MIN_SAMPLES of them must have a position to compare, NONE may sit where this anchor's chart would draw
 *     it, and they must all be off by the SAME shift. A copy moves every part by one vector. A chart dragged whole keeps
 *     every relative offset and all fit; parts the user nudged are off by different amounts, and the rest fit.
 * Anything less says nothing, and the update goes on as it did.
 *
 * A chart whose ANCHOR alone was dragged away is indistinguishable from a copy BY GEOMETRY and is read as one: the update redraws
 * and says its old shapes may still be on the slide, rather than deleting shapes nobody can vouch for. What tells them apart is the
 * anchor's own binding (`anchor-binding.ts`, `judgeList`): a binding taken at an earlier proven touch of the original names the
 * original and no copy. With it, the update deletes the parts the scene vouches for one for one (`provenByPlace`) and leaves the rest.
 *
 * COST: one `buildStoredScene` under the scene budget (`scene-limit.ts`), and only for a chart no part of which carries
 * an owner tag. A chart too big to rebuild, or a config that will not parse, says nothing.
 */
import type { SceneNode } from "../core/scene";
import type { ChartConfig } from "../core/types";
import { appendTo, maxOf, minOf } from "../core/agg";
import { trace } from "../core/trace";
import { configTagValue } from "./chart-tags";
import { isLive, loadedValue } from "./office-proxy-read";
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
 * Whether the listed shapes prove the list is not the one the old config on `anchor` was drawn with, and WHICH listed positions did the
 * proving: the parts whose name is unique and whose size is the scene's, all of them one shift away from where this anchor would draw them.
 * A part that is not among them is one the evidence says nothing about (a stranger on a reused id, a part the user changed).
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
 * The listed parts the scene vouches for ONE FOR ONE (the list is the scene's nodes after the anchor, in drawing order, which is how an
 * in-place update maps them): the shape has the node's name, a rect or text has the node's size, and its corner is one shift off
 * where this anchor would put it. A node that is not a box (a wedge, a line) cannot be measured here and is vouched by its name and its
 * place in the list alone; whoever deletes it still requires an engine-style name (`drawnByEngine`). A part that does not match is left.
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

/** What the update already knows of one entry's parts list: the anchor, and its old config tag, as the resolve sync loaded them. */
interface ListedAnchor {
  old: PowerPoint.Shape;
  wasConfig: PowerPoint.Tag | undefined;
  it: { target: { partIds?: string[] } };
}

/** The same evidence, with the positions in the list that supplied it (empty unless the list is off). Never throws. */
export function listFitProof(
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
}

/**
 * `listIsNotThisAnchors`, and one more question when the answer is yes: is this anchor provably the ORIGINAL, whose anchor alone was
 * dragged, and not a copy whose list names the original's shapes? Geometry cannot say (both sit one shift from their list). The anchor's
 * own binding can: it was taken at a proven touch of the original, names that shape and no copy (a copy has its own shape id, and
 * another slide's twin another slide id; `anchor-binding.ts`). Asked of the host only then, in one short sync that never costs an error.
 *
 * NOTHING ELSE CHANGES THE VERDICT. A list another chart names, a list some part of which carries an owner tag, and a chart with no binding
 * ARE NOT HERE (`listFitProof` says no, or the binding does not answer), and the list stays "not this chart's", as before.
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
  if (!fit.off) return { notMine: false };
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
