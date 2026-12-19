/**
 * Who else names a chart's parts, and whether the shapes fit the chart that says they are its own.
 *
 * Pure: every function takes plain values, so what `partsNamedByAnotherChart`
 * decides from a slide can be read and tested without a host. See that function
 * for why a parts tag cannot be trusted and what the rules protect.
 *
 * ONE INDEX PER SLIDE. The check used to compare every shape's parts tag with
 * every chart's list, pair by pair: shapes x charts x list length, which a deck
 * where every shape lists every id turned into 25 seconds for 120 charts. The
 * tags are read into one inverted index (id -> the shapes that claim it) and a
 * chart is answered from its own list alone. The parse is BUDGETED: a slide
 * whose tags name more than `MAX_CLAIM_IDS_PER_SLIDE` ids in all stops being read,
 * and a slide that could not be read to the end cannot rule that no other tag
 * names a chart's parts, so none of its charts deletes any (`exhausted`).
 *
 * THE BUDGET IS IN IDS AND IN BYTES. Ids alone left a hole: a tag may be 2 MiB
 * and name one id (the same id over and over), or none (numbers), so 300 decoy
 * shapes cost about 5 s of parsing and spent none of the id budget. A slide's
 * tags may now be read for `MAX_CLAIM_BYTES_PER_SLIDE` in all; what is past it is
 * not parsed, and the slide counts as exhausted, which fails closed.
 */
import type { Scene, SceneNode } from "../core/scene";
import { MAX_PART_IDS } from "./chart-tags";
import { polygonFirstEdgeCorners, wedgeFanFrame } from "./fan-geometry";

/** Twice what one slide can hold: more ids than that in the parts tags of one slide is not a deck anyone drew. */
export const MAX_CLAIM_IDS_PER_SLIDE = MAX_PART_IDS * 2;

/**
 * The most parts-tag text one slide's shapes are read for, in all (8 MiB: the largest legitimate tag is
 * 2 MiB and a slide that needs four of them is not one anyone drew). The count is of what the host sent,
 * before any parse, so a decoy costs its length once and not its parse.
 */
export const MAX_CLAIM_BYTES_PER_SLIDE = 8 * 1024 * 1024;

/** The most index entries one slide's charts are walked through: a bound on the sum, however the tags are shaped. */
const MAX_CLAIM_WORK_PER_SLIDE = MAX_CLAIM_IDS_PER_SLIDE * 8;

/** The shapes of one slide that name parts, as an inverted index. */
export interface ClaimIndex {
  /** Each id -> the shapes whose parts tag names it, in slide order. */
  claims: Map<string, string[]>;
  /** Each claiming shape -> how many distinct ids its tag names. */
  size: Map<string, number>;
  /** True when the parse budget ran out before every tag was read. */
  exhausted: boolean;
  /** What is left of the walk budget; spent by `claimsAgainst`. */
  work: number;
}

/** A shape's parts tag, read lazily so a tag past the budget is never parsed. */
export interface ClaimingShape {
  id: string;
  /** The length of the tag the host sent, which costs nothing to ask; 0 for a shape with none. */
  bytes: () => number;
  read: () => string[] | undefined;
}

/** Read the tags of a slide's shapes into one index, up to the parse budget. */
export function buildClaimIndex(shapes: Iterable<ClaimingShape>): ClaimIndex {
  const index: ClaimIndex = { claims: new Map(), size: new Map(), exhausted: false, work: MAX_CLAIM_WORK_PER_SLIDE };
  let budget = MAX_CLAIM_IDS_PER_SLIDE;
  let bytes = MAX_CLAIM_BYTES_PER_SLIDE;
  for (const shape of shapes) {
    if (index.exhausted) break;
    const size = shape.bytes();
    if (size > bytes) {
      index.exhausted = true;
      break;
    }
    bytes -= size;
    const ids = shape.read();
    if (!ids) continue;
    if (ids.length > budget) {
      index.exhausted = true;
      break;
    }
    budget -= ids.length;
    index.size.set(shape.id, ids.length);
    for (const n of ids) {
      const there = index.claims.get(n);
      if (there) there.push(shape.id);
      else index.claims.set(n, [shape.id]);
    }
  }
  return index;
}

/** How the other shapes' parts tags stand against one chart's list. */
export interface ClaimsAgainst {
  /** Shapes whose list is exactly this chart's: a copy of it, or a forgery of it. */
  identical: string[];
  /** This chart's ids that some shape with a DIFFERENT list also names. */
  overlap: Set<string>;
  /** The walk budget ran out: nothing can be said, so nothing is deleted. */
  unknown: boolean;
  /** One shape that names some of this chart's ids, for the trace. */
  firstOther: string | undefined;
}

/** Walk one chart's own list against the index. The cost is the chart's list times those who claim each id. */
export function claimsAgainst(own: string, mine: ReadonlySet<string>, index: ClaimIndex): ClaimsAgainst {
  const out: ClaimsAgainst = { identical: [], overlap: new Set(), unknown: false, firstOther: undefined };
  const count = new Map<string, number>();
  for (const n of mine) {
    const there = index.claims.get(n);
    if (!there) continue;
    index.work -= there.length;
    if (index.work < 0) return { ...out, unknown: true };
    for (const c of there) if (c !== own) count.set(c, (count.get(c) ?? 0) + 1);
  }
  const different = new Set<string>();
  for (const [c, k] of count) {
    out.firstOther ??= c;
    if (k === mine.size && index.size.get(c) === mine.size) out.identical.push(c);
    else different.add(c);
  }
  if (!different.size) return out;
  for (const n of mine) {
    for (const c of index.claims.get(n) ?? []) {
      if (!different.has(c)) continue;
      out.overlap.add(n);
      break;
    }
  }
  return out;
}

/** What the host said about one shape's place. A field is absent when the host did not answer. */
export interface Placed {
  name?: string;
  left?: number;
  top?: number;
}

/** How far a part may sit from where its chart's scene puts it, in points, before it does not fit. */
const PLACE_TOLERANCE = 3;

/** The corner of a node's box, for the kinds the host frames by it. */
function cornerOf(n: SceneNode): [number, number] | undefined {
  switch (n.kind) {
    case "rect":
    case "chevron":
    case "text":
      return [n.x, n.y];
    case "ellipse":
      return [n.cx - n.rx, n.cy - n.ry];
    case "line":
      return [Math.min(n.x1, n.x2), Math.min(n.y1, n.y2)];
    default:
      return undefined;
  }
}

/**
 * Where the host puts the first shape this node draws: the chart's ANCHOR, when
 * the node is the scene's first. Its corner for the kinds the host frames by one,
 * and for the kinds it does not, where that kind's first shape lands (the first
 * spoke of a wedge's fan, the first edge of a polygon; see `fan-geometry.ts`).
 * A list, because a polygon's edge is framed one of two ways and which is a fact
 * about the host; empty when the node says nothing about where its shape is.
 */
function anchorCornersOf(n: SceneNode): [number, number][] {
  switch (n.kind) {
    case "wedge": {
      const f = wedgeFanFrame(n, 0);
      return [[f.left, f.top]];
    }
    case "polygon":
      return polygonFirstEdgeCorners(n);
    case "symbol":
      return [[n.cx - n.size, n.cy - n.size]];
    default: {
      const at = cornerOf(n);
      return at ? [at] : [];
    }
  }
}

const finite = (n: number | undefined): n is number => typeof n === "number" && Number.isFinite(n);

/**
 * Do these listed shapes sit around this anchor where THIS chart's scene says its
 * parts sit around its anchor?
 *
 * THE EVIDENCE ONE OF TWO IDENTICAL LISTS HAS AND THE OTHER LACKS. A copy's tag
 * is verbatim, so the list names the original's shapes; but a part is drawn at
 * its node's place relative to the chart's anchor (the first shape node 0
 * draws), and that is a fact about the shapes and the anchor, not about any tag. The chart the shapes were
 * drawn for finds them where its scene puts them; a Ctrl+D copy, whose anchor
 * has moved on, or a forgery sitting anywhere else, does not.
 *
 * Compared by NAME: a listed part is matched with the node of the same name, and
 * an offset from the anchor within `PLACE_TOLERANCE` of the node's offset from
 * where node 0's first shape is drawn counts for it (a corner for most kinds, the
 * first spoke of a wedge's fan or the first edge of an outline for the others:
 * `anchorCornersOf`). A name the scene has no node for, a node kind the host
 * frames by something other than a corner, and a field the host did not answer
 * are no evidence either way; the wedges and outlines of the scene are in that
 * last group, so a pie is judged by its text and its other boxes.
 *
 * THIS IS ONE HALF OF THE OWNERSHIP RULE, and the half a claimant can write for
 * itself, since the scene comes from its own config tag: see `ownsIdenticalList`
 * in `parts-named.ts`, which also asks that no peer fit ITS scene. It fits when at least three quarters of what could
 * be compared agree, and when at least min(3, listed) parts could be compared:
 * nothing compared is nothing proved.
 */
export function partsFitScene(scene: Scene | undefined, anchor: Placed | undefined, parts: readonly Placed[]): boolean {
  if (!scene?.nodes.length || !anchor || !finite(anchor.left) || !finite(anchor.top)) return false;
  const origins = anchorCornersOf(scene.nodes[0]);
  if (!origins.length) return false;
  const byName = new Map<string, [number, number][]>();
  for (let i = 1; i < scene.nodes.length; i++) {
    const node = scene.nodes[i];
    const at = cornerOf(node);
    if (!at || !node.name) continue;
    const there = byName.get(node.name);
    if (there) there.push(at);
    else byName.set(node.name, [at]);
  }
  return origins.some((origin) => partsFitOrigin(byName, origin, anchor as Required<Placed>, parts));
}

/** The comparison itself, for one candidate place of the anchor's own shape. */
function partsFitOrigin(
  byName: ReadonlyMap<string, [number, number][]>,
  origin: [number, number],
  anchor: { left: number; top: number },
  parts: readonly Placed[],
): boolean {
  let compared = 0;
  let matched = 0;
  for (const p of parts) {
    if (!p.name || !finite(p.left) || !finite(p.top)) continue;
    const nodes = byName.get(p.name);
    if (!nodes) continue;
    compared++;
    const dx = p.left - anchor.left;
    const dy = p.top - anchor.top;
    if (
      nodes.some(
        (at) =>
          Math.abs(dx - (at[0] - origin[0])) <= PLACE_TOLERANCE &&
          Math.abs(dy - (at[1] - origin[1])) <= PLACE_TOLERANCE,
      )
    )
      matched++;
  }
  return compared >= Math.min(3, parts.length) && compared > 0 && matched >= compared * 0.75;
}
