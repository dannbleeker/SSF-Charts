/**
 * Who else names a chart's parts: the evidence for a part that carries no owner tag.
 *
 * Pure: every function takes plain values, so it can be tested without a host. A part's own owner tag is checked elsewhere; this is
 * what a part without one is judged by.
 *
 * THERE IS NO PROOF FROM GEOMETRY. Letting the chart whose stored scene fits the listed shapes own an identical list can be forged
 * (the claimant writes its own scene) and fails the honest owner once the user nudges its anchor. An identical list on a part with no
 * owner is owned by nobody.
 *
 * ONE INDEX PER SLIDE. The tags are read into one inverted index (id -> the shapes that claim it), so a chart is answered from its own
 * list alone instead of by comparing every shape with every chart. The parse is BUDGETED, in ids (`MAX_CLAIM_IDS_PER_SLIDE`) and in
 * characters (`MAX_CLAIM_CHARS_PER_SLIDE`: a decoy tag may be 2 MiB and name no id at all). A slide past either budget is `exhausted`:
 * it cannot rule that no other tag names a chart's parts, so none of its charts deletes any (fails closed).
 */
import { MAX_PART_IDS } from "./chart-tags";

/** Twice what one slide can hold: more ids than that in the parts tags of one slide is not a deck anyone drew. */
export const MAX_CLAIM_IDS_PER_SLIDE = MAX_PART_IDS * 2;

/**
 * The most parts-tag text one slide's shapes are read for, in all, counted by `.length` (8 Mi characters: four times the largest
 * legitimate tag). The count is taken before any parse, so a decoy costs its length once and not its parse.
 */
export const MAX_CLAIM_CHARS_PER_SLIDE = 8 * 1024 * 1024;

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
  let bytes = MAX_CLAIM_CHARS_PER_SLIDE;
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
