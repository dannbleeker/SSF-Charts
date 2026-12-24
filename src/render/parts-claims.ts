/**
 * Who else names a chart's parts: the evidence for a part that carries no owner tag.
 *
 * Pure: every function takes plain values, so what `partsNamedByAnotherChart`
 * decides from a slide can be read and tested without a host. See that function
 * for why a parts tag cannot be trusted and what the rules protect. A part drawn
 * by this build names its chart (`CHART_OWNER_TAG`) and never comes here; this is
 * what an older build's parts, and a shape no chart tagged, are judged by.
 *
 * THERE IS NO PROOF FROM GEOMETRY. An identical list was once owned by the chart
 * whose stored scene found the listed shapes around its anchor, and a peer that
 * fitted its own scene refused the claimant. Both halves failed: the claimant
 * writes its own scene, and the victim stops fitting its own the moment the
 * user nudges its anchor (a forger at the old spot then owned the list), an
 * honest original past 16 peers was blocked, and a bare pie never fitted at all.
 * An identical list on a part with no owner is now owned by nobody.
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
 * THE BUDGET IS IN IDS AND IN CHARACTERS. Ids alone left a hole: a tag may be 2 MiB
 * and name one id (the same id over and over), or none (numbers), so 300 decoy
 * shapes cost about 5 s of parsing and spent none of the id budget. A slide's
 * tags may now be read for `MAX_CLAIM_CHARS_PER_SLIDE` in all; what is past it is
 * not parsed, and the slide counts as exhausted, which fails closed.
 */
import { MAX_PART_IDS } from "./chart-tags";

/** Twice what one slide can hold: more ids than that in the parts tags of one slide is not a deck anyone drew. */
export const MAX_CLAIM_IDS_PER_SLIDE = MAX_PART_IDS * 2;

/**
 * The most parts-tag text one slide's shapes are read for, in all, counted by `.length` (8 Mi characters: the largest legitimate tag is
 * 2 Mi characters and a slide that needs four of them is not one anyone drew). The count is of what the host sent,
 * before any parse, so a decoy costs its length once and not its parse.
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
