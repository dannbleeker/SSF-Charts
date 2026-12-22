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
 * A chart whose ANCHOR alone was dragged away is indistinguishable from a copy and is read as one: the update redraws
 * and says its old shapes may still be on the slide, rather than deleting shapes nobody can vouch for.
 *
 * COST: one `buildStoredScene` under the scene budget (`scene-limit.ts`), and only for a chart no part of which carries
 * an owner tag. A chart too big to rebuild, or a config that will not parse, says nothing.
 */
import type { SceneNode } from "../core/scene";
import type { ChartConfig } from "../core/types";
import { maxOf, minOf } from "../core/agg";
import { trace } from "../core/trace";
import { configTagValue } from "./chart-tags";
import { isLive, loadedValue } from "./office-proxy-read";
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

/** True when the listed shapes prove the list is not the one the old config on `anchor` was drawn with. */
function listOffItsAnchor(
  config: ChartConfig,
  anchor: PowerPoint.Shape,
  shapes: readonly (PowerPoint.Shape | undefined)[],
): boolean {
  const scene = buildStoredScene(config);
  const n0 = scene.nodes[0];
  const aLeft = read(anchor, "left");
  const aTop = read(anchor, "top");
  if (!n0 || !boxed(n0) || aLeft === undefined || aTop === undefined || !n0.name) return false;
  if (loadedValue(() => anchor.name) !== n0.name) return false;
  const inScene = new Map<string, number>();
  for (const n of scene.nodes) if (n.name) inScene.set(n.name, (inScene.get(n.name) ?? 0) + 1);
  const byName = new Map<string, PowerPoint.Shape[]>();
  for (const s of shapes) {
    const nm = s && loadedValue(() => s.name);
    if (s && nm) byName.set(nm, [...(byName.get(nm) ?? []), s]);
  }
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
        return false;
    } else {
      if (w === undefined) continue;
      if (Math.abs(w - n.w) > SIZE_TOLERANCE) return false;
    }
    proof++;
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
  return (
    proof >= MIN_PROOF &&
    seen >= MIN_SAMPLES &&
    fit === 0 &&
    spread(off.dx) <= FIT_TOLERANCE &&
    spread(off.dy) <= FIT_TOLERANCE
  );
}

/** What the update already knows of one entry's parts list: the anchor, and its old config tag, as the resolve sync loaded them. */
interface ListedAnchor {
  old: PowerPoint.Shape;
  wasConfig: PowerPoint.Tag | undefined;
  it: { target: { partIds?: string[] } };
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
  if (!ids.length || verdict.foreign || verdict.owned?.size || (verdict.leave?.size ?? 0) >= ids.length) return false;
  if (!isLive(entry.old)) return false;
  try {
    const cfg = entry.wasConfig && configTagValue(entry.wasConfig);
    const shapes = parts.map((p, k) => (isLive(p) ? p : listed[k]));
    if (!cfg || !listOffItsAnchor(JSON.parse(cfg) as ChartConfig, entry.old, shapes)) return false;
  } catch {
    return false;
  }
  trace("update", "the listed parts do not sit where this anchor's chart would draw them: not this chart's list", {
    parts: ids.length,
  });
  return true;
}
