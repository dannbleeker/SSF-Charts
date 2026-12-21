/**
 * Which of an update's listed parts are the updated chart's to rewrite or delete.
 *
 * Split out of `update-chart.ts`; the index and the evidence it reads are pure
 * and live in `parts-claims.ts`.
 *
 * An ungrouped chart's identity is its parts tag: the anchor carries the ids of
 * the chart's other shapes, and the update resolves them on the slide and treats
 * whatever it finds as the chart. That is only true while the tag is on the
 * shape that drew them, and a deck we did not write can put any tag on its own
 * shapes: a forged list naming a neighbour's parts, a Ctrl+D copy whose tag is
 * the original's verbatim, a list that overlaps another's.
 *
 * THE PARTS SAY WHOSE THEY ARE. Every part this build draws carries
 * `POWERCHART_OWNER`, the id of the anchor that drew it and that anchor's draw nonce (`owner-tags.ts`). A
 * forger controls its own shapes and their tags and cannot write a tag on its
 * victim's shapes, and a shape id is unique on its slide, so the evidence cannot
 * be forged: a listed part is the updating chart's to delete only when its owner
 * IS the updating chart's anchor id and the nonce its anchor holds now (an id
 * can be reused after a delete, a nonce is new for every draw). A Ctrl+D copy has a new anchor id and its
 * parts' tags are copied verbatim, so the copy's tags name the original: the
 * original deletes its own parts whatever else lists them (but see the nonce rule
 * below), and the copy deletes none of the original's.
 *
 * A NONCE ANOTHER SHAPE HOLDS IS NO PROOF. The nonce is deck content and a copy carries
 * it, so a shape that took a freed id and the copy's nonce would pass the test above.
 * The claims sync reads the draw tag of every shape on the slide (`sharedNonces`; an empty or
 * absent tag holds no nonce, only a failed read is silent). PLACEHOLDERS ARE READ TOO, though
 * every other sweep skips them (office-js#6237: the web's date placeholder rejects any call
 * addressed to it, a tag read included, and the whole sync): their draw tag alone is read after
 * the claims sync (`readPlaceholderDraws`), in syncs of at most 200 whatever the slide holds (a
 * photo-grid slide with many placeholders is read in full, never counted as silent). THE KNOWN REFUSERS ARE NOT ASKED: a placeholder carrying one of PowerPoint's whole default furniture names ("Date
 * Placeholder 3", "Footer Placeholder 4", "Slide Number Placeholder 5", "Header Placeholder 2", Danish "Pladsholder til
 * dato 3"; `isFurniturePlaceholder`, read off the listing sync, so no call is addressed to it)
 * counts as holding no nonce without a read. A web deck with Header & Footer holds three per slide, and
 * the bisect below, which finds one refuser per few syncs, spent its whole budget on the first slides
 * and failed every other slide closed: the cost of the whole read is now four syncs for any number
 * of slides, plus one more per further `PLACEHOLDERS_PER_SYNC` (200) placeholders to be asked. A refuser the name does not give away (another language, a renamed shape) rejects the read
 * and is bisected to, in about log2(n) + 2 syncs per refuser and inside one `BATCH_TIMEOUT_MS` for the
 * whole read, and the name it is found under spares every same-named placeholder of the other slides.
 * The bisecting syncs are bounded by `MAX_BISECT_SYNCS` (300) for the whole read (with no count at all, 200 refusers named one
 * each cost 1,390 syncs and 45 s; a count of 40 failed a German or French web deck, whose three furniture names are
 * unknown to us, on every slide past the first group: 100 slides of one layout failed 50, 400 failed all). Every group
 * is asked, in order, and a rejected one is searched AT ONCE, so the names found refusing spare every later group
 * before it is asked (one layout of 3 names over 1,500 slides: 45 syncs; two layouts over 600: 56). The search probes
 * at the average gap between the refusers found, so a group dense in refusers is not halved from the top for each
 * (one uniquely named refuser a slide over 50 slides: 249 syncs, none failed). A slide in a group that answered is read
 * whatever the refusers elsewhere cost; what the budget leaves unasked fails its slide closed. A name that only STARTS like furniture
 * ("Footer notes", "Header image", "Date picker") is not furniture: it is read, and bisected to if it refuses.
 * RESIDUAL: a readable placeholder a deck gives exactly a default furniture name is not read.
 * A HUNG read is bounded by that same deadline, not by 45 s each. TWO DIFFERENT THINGS can leave a
 * placeholder unread, and they are judged differently: a placeholder the host rejects ALONE (the date
 * and footer placeholders on the web) counts as holding no nonce, but a placeholder left unasked
 * because the deadline ran out is unknown, and its slide FAILS CLOSED (recorded as a
 * failed read: the nonce-owned parts are left, and may be left as strays). Calling them "no nonce"
 * hid a readable placeholder that held the chart's nonce behind a refuser or behind padding. Failing closed for a placeholder rejected alone
 * would leave strays on every update of any web deck with Header & Footer. RESIDUAL: such a
 * placeholder can hold a copied nonce unseen, the same class as the cross-slide copy. A readable
 * placeholder is counted like any shape. They stay out of
 * the parts index, the owner and config reads and `byId`, as before. An
 * updating anchor whose nonce any other shape holds, or whose neighbours would not
 * answer, has its nonce-owned parts left alone (strays). The redraw mints a fresh nonce:
 * the cost is one update after a Ctrl+D, and only this slide is read.
 *
 * A BARE-ID OWNER is what the build before nonces wrote (and its anchor holds no nonce). On
 * an anchor with no nonce it is the proof it was: the part names this anchor and a Ctrl+D copy
 * has another id. Residual, as before nonces: a freed id plus a bare owner can be taken.
 *
 * Cut and paste changes the ids and so the owner no
 * longer matches: strays, never a wrong delete. A part whose owner is somebody
 * else's, or whose tag the host would not answer for, is never touched.
 *
 * A PART WITH NO OWNER TAG was drawn by an older build (or its write was refused:
 * `owner-tags.ts`). It falls back to what was all there was: a chart whose list
 * no other shape names, and whose shapes carry an engine-style name
 * (`part-evidence.ts`). For those parts, an IDENTICAL list shared with any other
 * chart deletes nothing (a Ctrl+D copy and a forgery cannot be told apart by the
 * shapes, and there is no proof from geometry: the first one was forgeable by the
 * claimant, the next by nudging the victim), and a list that overlaps another's
 * without being identical loses the shared ids. The next redraw writes owners, so
 * a legacy chart is in that state for one update.
 *
 * The legacy rules read every other shape's parts tag into one inverted index per
 * slide (`parts-claims.ts`), three syncs for the whole batch (the listing, which tags are there, their
 * text) and none at all when no chart has a parts list. THE OWNER TAGS RIDE THE SAME SYNCS as that index: the
 * listed shapes are read for the owner tag alongside, so owners cost no sync of
 * their own and no more reads than the slide's own shapes (the lists are
 * intersected with the slide before they reach here).
 *
 * BOUNDED: the index is budgeted in ids and bytes (`parts-claims.ts`); a slide
 * past the budget rules out nothing, so its legacy parts are left alone. Owner
 * tags are not behind that budget: a part that names its chart needs no neighbour.
 *
 * WHAT STAYS IS SAID. A part this judging leaves is safe and was once silent. `PartsVerdict.another` is the part of
 * `leave` that provably belongs to another chart; the rest of what an update kept, counted from the list it was asked
 * about after the redraw (`shapesKeptOnTheSlide`), is reported as `leftKept`.
 *
 * FAILS CLOSED. A read that throws (a refused sync, the batch deadline a slide
 * full of heavy decoy tags can cause) and a slide the host would not list both
 * leave the question unanswered, and an unanswered question is not "nobody names
 * these parts": every chart whose answer is missing is treated as FOREIGN, so
 * its parts are neither rewritten in place nor deleted by a redraw and only the
 * anchor is redrawn. An owner tag the host would not answer for leaves THAT part
 * alone. The cost is a stray under a redraw on a host that is failing anyway;
 * the alternative was deleting another chart's shapes.
 */
import { trace } from "../core/trace";
import {
  CHART_DRAW_TAG,
  CHART_OWNER_TAG,
  CHART_PARTS_TAG,
  CHART_TAG,
  isFurniturePlaceholder,
  isPlaceholderShape,
  partIdsOf,
} from "./chart-tags";
import { bareSync, boundedSync } from "./host-deadline";
import { BATCH_TIMEOUT_MS } from "./host-timing";
import { errorText } from "./office-error-text";
import { loadedItems, loadedValue, tagValue, untrack } from "./office-proxy-read";
import {
  buildClaimIndex,
  claimsAgainst,
  MAX_CLAIM_BYTES_PER_SLIDE,
  type ClaimIndex,
  type ClaimsAgainst,
} from "./parts-claims";
import type { EditTarget } from "./render-types";

/** What `partsNamedByAnotherChart` reads off an entry: the target whose list is judged. */
export interface NamedEntry {
  it: { target: EditTarget };
}

/** What the update may do with each chart's listed parts. */
export interface PartsVerdict<E> {
  /** Charts whose question went unanswered: none of their parts is touched. */
  foreign: Set<E>;
  /** Per chart, the listed ids to leave alone: another chart's anchor, a part owned by another, a legacy part nobody can vouch for. */
  leave: Map<E, Set<string>>;
  /** Per chart, the listed ids whose owner tag names this chart: deletable without a name test. */
  owned: Map<E, Set<string>>;
  /**
   * Per chart, the part of `leave` that PROVABLY belongs to another chart (its anchor, or a part whose owner tag names a
   * different anchor or draw). The rest of `leave` is unproven either way, and an update that kept those says so.
   */
  another: Map<E, Set<string>>;
}

/** One slide, read: every shape's parts tag in an index, the shapes by id, the listed shapes' owner tags and the config tags of listed anchors. */
interface SlideClaims {
  slideId: string;
  index: ClaimIndex;
  byId: Map<string, PowerPoint.Shape>;
  configs: Map<string, PowerPoint.Tag>;
  owners: Map<string, PowerPoint.Tag>;
  /** The draw nonce of each updated chart's anchor, by anchor id. */
  draws: Map<string, PowerPoint.Tag>;
  /** The draw nonce of EVERY other shape, by shape id: a nonce a second shape holds proves nothing. */
  drawsOfOthers: Map<string, PowerPoint.Tag>;
  /** The placeholders on the slide: out of every read above, their draw tag only is read (`readPlaceholderDraws`). */
  placeholders: PowerPoint.Shape[];
  /** What each placeholder's draw tag said, or that it would not say. */
  placeholderDraws: DrawRead[];
  /** The updated anchors whose nonce another shape on the slide holds, or whose neighbours would not say. */
  sharedNonce: Set<string>;
  /** The shapes whose draw tag was NOT asked for, the slide's byte budget having closed first: they hold an unknown nonce. */
  unreadDraws: Set<string>;
  /** The listed shapes whose owner tag was not asked for (a budget closed) or was too long to be one: owner unknown. */
  unreadOwners: Set<string>;
  read: PowerPoint.Tag[];
}

/**
 * Judge each ungrouped chart's listed parts: which are its own to rewrite or delete.
 * See the header for the rules.
 */
export async function partsNamedByAnotherChart<E extends NamedEntry>(
  context: PowerPoint.RequestContext,
  entries: E[],
): Promise<PartsVerdict<E>> {
  const verdict: PartsVerdict<E> = { foreign: new Set(), leave: new Map(), owned: new Map(), another: new Map() };
  const { foreign } = verdict;
  const listed = entries.filter((e) => e.it.target.partIds?.length && e.it.target.shapeId);
  if (!listed.length) return verdict;
  // Each chart's list as a Set, built once: it is asked of every neighbour.
  const idSets = new Map<E, Set<string>>(listed.map((e) => [e, new Set(e.it.target.partIds)]));
  const bySlide = new Map<string, E[]>();
  for (const e of listed) bySlide.set(e.it.target.slideId, [...(bySlide.get(e.it.target.slideId) ?? []), e]);
  try {
    const slides = await readSlideClaims(context, bySlide);
    // A slide the host would not list has no entry: its charts are unanswered, so foreign.
    const answered = new Set(slides.map((sl) => sl.slideId));
    for (const [slideId, charts] of bySlide) {
      if (answered.has(slideId)) continue;
      trace("update", "a slide would not list its shapes — treating its charts' parts as another chart's", { slideId });
      for (const e of charts) foreign.add(e);
    }
    const claims = collectClaims(slides, bySlide, idSets);
    for (const slide of slides) {
      for (const e of bySlide.get(slide.slideId)!) judgeChart(e, idSets.get(e)!, slide, claims.get(e), verdict);
      for (const p of [...slide.read, ...slide.configs.values()]) untrack(p);
    }
  } catch (err) {
    trace("update", "could not ask who else names a chart's parts", { error: errorText(err) });
    // Unanswered is not "nobody": every listed chart keeps its parts.
    for (const e of listed) foreign.add(e);
  }
  return verdict;
}

/** A tag proxy asked for its KEY alone: whether the tag is there, never its text. */
function keyOf(shape: PowerPoint.Shape, key: string): PowerPoint.Tag {
  const tag = shape.tags.getItemOrNullObject(key);
  tag.load("key");
  return tag;
}

/** One shape of a slide and the two tags of it whose text the claims index may need. */
interface ClaimAsk {
  slide: SlideClaims;
  id: string;
  parts: PowerPoint.Tag;
  /** The draw tag of a shape that is NOT an updated anchor (an anchor's is read with the owners). */
  draw: PowerPoint.Tag | undefined;
  /** Its tags were not asked for: the slide's byte budget closed first. */
  unread: boolean;
}

/** The most shapes whose parts and draw text one sync asks for FIRST: the transfer past a slide's budget is one batch of these. */
export const CLAIM_SHAPES_PER_SYNC = 8;

/**
 * The most shapes one claims sync asks for once the ramp has grown. The ramp starts at `CLAIM_SHAPES_PER_SYNC`,
 * multiplies by 4 after each sync whose tags came back ordinary (at most `CLAIM_SMALL_BYTES` a tag) and drops back at
 * the first that did not, so a slide with a chart of a thousand parts is not a hundred syncs. What a hostile deck can
 * still do is put ordinary shapes first and then this many shapes of 32 MiB tags: one batch, bounded and not small.
 */
export const CLAIM_SHAPES_PER_SYNC_MAX = 64;
const CLAIM_SMALL_BYTES = 4 * 1024;

/**
 * The flat part of the syncs the claims read may spend on tag TEXT, for all its slides together (`claimValueSyncs` adds one per
 * `CLAIM_SHAPES_PER_SYNC_MAX` anchors and listed parts' owners). What is left unasked is not read:
 * its slide fails closed (its charts' parts are left where they are), as a tag past a slide's byte budget does.
 */
export const MAX_CLAIM_VALUE_SYNCS = 40;

/** The most tag text, in characters, the claims read receives in all (a slide is held to `MAX_CLAIM_BYTES_PER_SLIDE`). */
export const MAX_CLAIM_BYTES_PER_RUN = 4 * MAX_CLAIM_BYTES_PER_SLIDE;

/**
 * The longest an owner tag (`<anchor id>:<128-bit nonce as hex>`) or a draw tag (the nonce) may be. A real one is
 * well under a hundred characters; a longer one is not ours, is never compared, and leaves its part (or fails its
 * slide) closed, because a host sends the whole tag before its length can be seen.
 */
export const MAX_NONCE_TAG_BYTES = 256;

/**
 * The syncs the claims read may spend on tag text: `MAX_CLAIM_VALUE_SYNCS`, and one more per `CLAIM_SHAPES_PER_SYNC_MAX`
 * anchors and listed parts' owners. A real deck's listed parts are owner tags of ~40 characters: fifty ungrouped
 * charts of 60 parts are 3,000 of them, and a flat 40 syncs left 578 old parts on the slides (Same Scale, "kept N").
 * Every OTHER shape's tags stay under the flat cap, since the shapes of a slide are the hostile deck's to multiply;
 * the byte budgets bound a read whose tags are not ordinary (the budget plus one ramped batch) whatever the syncs allow.
 */
function claimValueSyncs(items: ValueItem[]): number {
  return MAX_CLAIM_VALUE_SYNCS + Math.ceil(items.filter((it) => it.kind !== 2).length / CLAIM_SHAPES_PER_SYNC_MAX);
}

const isThere = (tag: PowerPoint.Tag): boolean => loadedValue(() => tag.isNullObject) === false;

/** One shape's tags to read by value, and what to record when they cannot be read or are not usable. */
interface ValueItem {
  slide: SlideClaims;
  tags: PowerPoint.Tag[];
  /** The text was not asked for (a budget closed), or came back past its tag's cap. */
  unusable: () => void;
  /** 0 an updated anchor, 1 a listed part's owner, 2 any other shape: the others have a ramp of their own. */
  kind: 0 | 1 | 2;
  /** Which of the tags are held to the nonce cap (owners and draws; a parts list is held by `partIdsOf`). */
  capped: PowerPoint.Tag[];
}

/** The tags to read by value, in the order they matter: updated anchors, then listed parts' owners, then every other shape. */
function claimValueItems(slides: SlideClaims[], asked: ClaimAsk[]): ValueItem[] {
  const anchors: ValueItem[] = [];
  const owners: ValueItem[] = [];
  const others: ValueItem[] = [];
  for (const a of asked) {
    const draw = a.draw ?? a.slide.draws.get(a.id);
    const tags = [a.parts, draw].filter((t): t is PowerPoint.Tag => !!t && isThere(t));
    if (!tags.length) continue;
    const unusable = () => {
      a.unread = true;
      a.slide.unreadDraws.add(a.id);
    };
    (a.draw ? others : anchors).push({
      slide: a.slide,
      tags,
      unusable,
      kind: a.draw ? 2 : 0,
      capped: draw && isThere(draw) ? [draw] : [],
    });
  }
  for (const slide of slides)
    for (const [id, tag] of slide.owners)
      if (isThere(tag))
        owners.push({ slide, tags: [tag], kind: 1, capped: [tag], unusable: () => slide.unreadOwners.add(id) });
  return [...anchors, ...owners, ...others];
}

/**
 * The text of the tags the key sync found, and no other, under one budget for the whole read.
 *
 * Every shape's parts tag and draw tag used to be transferred whole and counted against
 * `MAX_CLAIM_BYTES_PER_SLIDE` afterwards, and a 32 MiB tag of repeated bytes is ~32 KB in a .pptx. Then the owners
 * of the listed parts and the draw tags of the updated anchors were asked whole in the first sync whatever their
 * length (200 owner tags of 32 MiB: 6,400 MiB), and a slide's budget was its own, so twelve slides took twelve
 * (6,144 MiB). Now EVERY tag text goes through the batches below, anchors first, then the listed parts' owners, then
 * every other shape in slide order: a batch of `CLAIM_SHAPES_PER_SYNC` shapes that ramps while the tags are ordinary,
 * charged to its slide AND to `MAX_CLAIM_BYTES_PER_RUN`, and at most `claimValueSyncs(items)` syncs in all (`MAX_CLAIM_VALUE_SYNCS` and one more per 64 anchors and owners). What is
 * left is NOT asked and counts as unreadable (`ClaimAsk.unread`, `SlideClaims.unreadOwners`, `unreadDraws`), so its
 * slide fails closed: its charts' parts are left where they are. An owner or draw tag past `MAX_NONCE_TAG_BYTES`
 * is unusable the same way. An ordinary slide is read in the one sync it always was.
 */
async function readClaimValues(
  context: PowerPoint.RequestContext,
  slides: SlideClaims[],
  asked: ClaimAsk[],
): Promise<void> {
  const items = claimValueItems(slides, asked);
  const spent = new Map<SlideClaims, number>();
  let left = MAX_CLAIM_BYTES_PER_RUN;
  let syncs = claimValueSyncs(items);
  // Two ramps, one for the anchors and owners and one for every other shape: ordinary owners earn the others nothing.
  const size = [CLAIM_SHAPES_PER_SYNC, CLAIM_SHAPES_PER_SYNC];
  let at = 0;
  while (at < items.length) {
    const batch: ValueItem[] = [];
    const count = [0, 0];
    const got = [0, 0];
    for (; at < items.length; at++) {
      const it = items[at];
      const k = it.kind === 2 ? 1 : 0;
      if (syncs <= 0 || left <= 0 || (spent.get(it.slide) ?? 0) > MAX_CLAIM_BYTES_PER_SLIDE) {
        it.unusable();
        continue;
      }
      if (count[k] >= size[k]) break;
      count[k]++;
      for (const tag of it.tags) tag.load("value");
      batch.push(it);
    }
    if (!batch.length) continue;
    syncs--;
    await boundedSync(context, "reading which shapes name a chart's parts");
    for (const it of batch) {
      const bytes = it.tags.reduce((n, t) => n + (tagValue(t)?.length ?? 0), 0);
      got[it.kind === 2 ? 1 : 0] += bytes;
      left -= bytes;
      spent.set(it.slide, (spent.get(it.slide) ?? 0) + bytes);
      if (it.capped.some((t) => (tagValue(t)?.length ?? 0) > MAX_NONCE_TAG_BYTES)) it.unusable();
    }
    for (const k of [0, 1])
      if (count[k])
        size[k] =
          got[k] <= count[k] * CLAIM_SMALL_BYTES
            ? Math.min(CLAIM_SHAPES_PER_SYNC_MAX, size[k] * 4)
            : CLAIM_SHAPES_PER_SYNC;
  }
  if (syncs <= 0 || left <= 0)
    trace("update", "the claims read ran out of budget — the shapes it did not read fail their slide closed", {
      syncsLeft: syncs,
      bytesLeft: left,
    });
}

/** Three syncs for the whole batch: list the slides, ask which shapes carry a parts or draw tag (and which listed ones an owner), read the text of those. */
async function readSlideClaims<E extends NamedEntry>(
  context: PowerPoint.RequestContext,
  bySlide: Map<string, E[]>,
): Promise<SlideClaims[]> {
  const reads = [...bySlide.keys()].map((slideId) => {
    const shapes = context.presentation.slides.getItemOrNullObject(slideId).shapes;
    shapes.load("items/id,items/type,items/name");
    return { slideId, shapes };
  });
  await boundedSync(context, "listing a slide whose charts name their parts");
  const slides: SlideClaims[] = [];
  const asked: ClaimAsk[] = [];
  for (const { slideId, shapes } of reads) {
    const items = loadedItems(shapes);
    if (!items) continue;
    // EVERY shape on the slide has its parts tag read, whatever any list says.
    // This used to skip the shapes the updated charts' lists NAMED (they were
    // "ours"), and a list is the one thing a hostile deck controls: naming
    // victim B's anchor id kept B's tag from being read, the comparison
    // never ran, and B's parts were deleted. A chart is skipped against ITSELF
    // only (`claimsAgainst`), which is the only exemption there is.
    const anchors = new Set(bySlide.get(slideId)!.map((e) => e.it.target.shapeId));
    const listedBy = new Set(bySlide.get(slideId)!.flatMap((e) => e.it.target.partIds ?? []));
    const slide: SlideClaims = {
      slideId,
      index: undefined as unknown as ClaimIndex,
      byId: new Map(),
      configs: new Map(),
      owners: new Map(),
      draws: new Map(),
      drawsOfOthers: new Map(),
      placeholders: [],
      placeholderDraws: [],
      sharedNonce: new Set(),
      unreadDraws: new Set(),
      unreadOwners: new Set(),
      read: [],
    };
    for (const shape of items) {
      // Not a placeholder's, in THIS sync: see `isPlaceholderShape`. One on the slide
      // rejected this sync, the catch answered "nobody else names these
      // parts", and an edit of a Ctrl+D copy wrote over the original. Its draw tag alone is
      // read afterwards, in syncs of its own (`readPlaceholderDraws`).
      if (isPlaceholderShape(shape)) {
        slide.placeholders.push(shape);
        continue;
      }
      const id = loadedValue(() => shape.id);
      if (typeof id !== "string") continue;
      slide.byId.set(id, shape);
      if (listedBy.has(id)) {
        // A listed id that is ITSELF a chart's anchor (it carries a config tag)
        // is another chart, never this chart's part: see `leave`. Only whether it is there is asked, never its text.
        const config = keyOf(shape, CHART_TAG);
        slide.configs.set(id, config);
        // And who drew it, which is what makes a listed part deletable.
        const owner = keyOf(shape, CHART_OWNER_TAG);
        slide.owners.set(id, owner);
        slide.read.push(owner);
      }
      // The draw tag of EVERY shape: the nonce is readable deck content, a copy carries it, and
      // an anchor whose nonce a second shape holds cannot prove it drew its parts. An updated
      // anchor's own is the nonce it holds NOW, read before its redraw replaces it.
      const draw = keyOf(shape, CHART_DRAW_TAG);
      (anchors.has(id) ? slide.draws : slide.drawsOfOthers).set(id, draw);
      slide.read.push(draw);
      const parts = keyOf(shape, CHART_PARTS_TAG);
      asked.push({ slide, id, parts, draw: anchors.has(id) ? undefined : draw, unread: false });
      slide.read.push(parts);
    }
    slides.push(slide);
  }
  // KEY FIRST: which tags are there, then the text of those only (`readClaimValues`).
  await boundedSync(context, "reading which shapes carry a chart's tags");
  await readClaimValues(context, slides, asked);
  await readPlaceholderDraws(context, slides);
  for (const slide of slides) {
    const mine = asked.filter((a) => a.slide === slide);
    // Read lazily, so a tag past the slide's budget is never parsed.
    slide.sharedNonce = sharedNonces(slide);
    slide.index = buildClaimIndex(
      mine.map((a) => ({
        id: a.id,
        // A parts tag the byte budget left unasked is a tag too big to say: exhausted, so the slide fails closed.
        bytes: () => (a.unread ? Number.POSITIVE_INFINITY : (tagValue(a.parts)?.length ?? 0)),
        read: () => partIdsOf(a.parts, a.id),
      })),
    );
  }
  return slides;
}

/** The most placeholder draw tags asked in one sync: a crowded slide is read in several syncs, never skipped. */
const PLACEHOLDERS_PER_SYNC = 200;

/**
 * The most syncs ONE placeholder read spends hunting for refusers, for all its rejected groups together.
 * A refuser costs about log2(n) + 2 once per distinct NAME (the name then spares every placeholder that
 * holds it), so this is room for a dozen names and for one uniquely named refuser on each of 50 slides; 200
 * refusing placeholders with a name each (a deck that is hostile, not a web deck, whose refusers share
 * two or three names) cost 1,390 syncs and 45 s with only the deadline to stop them, and cost 352 syncs
 * for 50 such slides now (the groups asked first included). What the budget leaves unread fails its slide
 * closed, like what the deadline leaves, and never reads as "no nonce".
 */
export const MAX_BISECT_SYNCS = 300;

interface PlaceholderAsk {
  slide: SlideClaims;
  shape: PowerPoint.Shape;
}

/**
 * Read the draw tag of every placeholder, apart from the sweep that skips them.
 *
 * A placeholder is skipped by every sweep over a slide's shapes because the date one rejects ANY
 * call addressed to it on the web, and takes the whole sync with it (`isPlaceholderShape`). But the
 * add-in never tagging one proves nothing about a deck we did not write: a placeholder can hold a
 * chart's draw nonce, and a nonce another shape holds is what `sharedNonces` counts. So the tags are
 * read here, every slide's placeholders in syncs of at most `PLACEHOLDERS_PER_SYNC`: a crowded slide
 * (a photo-grid layout) is read in full and is never treated as silent. A rejected sync is bisected
 * to find the refusers, in further syncs inside ONE
 * `BATCH_TIMEOUT_MS` for the whole read, so a refuser costs its own half of a sync and not a sync
 * per placeholder of the deck. Placeholders named like page furniture are not asked (the known #6237
 * refusers: they count as holding no nonce), and one rejected even alone counts the same. Any not yet
 * read when the syncs or the time run out are unknown and fail their slide closed (the residual is in
 * the header).
 */
async function readPlaceholderDraws(context: PowerPoint.RequestContext, slides: SlideClaims[]): Promise<void> {
  const everyone: PlaceholderAsk[] = slides.flatMap((slide) => slide.placeholders.map((shape) => ({ slide, shape })));
  const run: PlaceholderRun = {
    context,
    deadline: Date.now() + BATCH_TIMEOUT_MS,
    unread: [],
    refuserNames: new Set(),
    left: MAX_BISECT_SYNCS,
    cleared: 0,
    found: 0,
  };
  // The date, footer and slide-number placeholders are the known refusers and are not asked at all: a
  // deck with Header & Footer holds three per slide, and bisecting for them one slide at a time spent the
  // whole budget on the first slides and failed every other slide closed. They count as holding no nonce,
  // the same decision as for any placeholder the host rejects alone.
  const askable = everyone.filter(({ slide, shape }) => {
    if (!isFurniturePlaceholder(shape)) return true;
    slide.placeholderDraws.push({ state: "none" });
    return false;
  });
  // EVERY group is asked, in order, whatever the refusers of another group cost: asking is not bisecting and is
  // never counted against the budget, so a slide in a group that answered is read in full. A group that is
  // rejected is searched AT ONCE, so the names it is found refusing under spare every later group before it is
  // asked (a web deck in another language holds the same three furniture names on every slide: they cost one
  // search, not one per group of 200). The searches spend one budget of `MAX_BISECT_SYNCS` for the whole read.
  for (let at = 0; at < askable.length; at += PLACEHOLDERS_PER_SYNC) {
    const group = skipRefuserNames(run, askable.slice(at, at + PLACEHOLDERS_PER_SYNC));
    if (!group.length) continue;
    if (run.deadline - Date.now() <= 0) run.unread.push(...group);
    else if (!(await askPlaceholders(run, group))) await findRefusers(run, group);
  }
  // Groups the budget or the deadline left unasked hold readable placeholders as likely as a refuser:
  // those slides cannot be proven free of a copied nonce, so they fail closed like any failed read.
  for (const { slide } of run.unread) slide.placeholderDraws.push({ state: "failed" });
  if (run.unread.length)
    trace("update", "placeholders were left unread when the syncs or the time ran out — their slides fail closed", {
      unread: run.unread.length,
    });
}

interface PlaceholderRun {
  context: PowerPoint.RequestContext;
  deadline: number;
  unread: PlaceholderAsk[];
  /** Names of placeholders found rejecting alone: the same-named placeholder of every other slide is the same layout's, and is not asked. */
  refuserNames: Set<string>;
  /** Bisecting syncs the whole read may still spend: what is left of `MAX_BISECT_SYNCS`. */
  left: number;
  /** Placeholders the searches have seen answer, and refusers they have found: the density of refusers so far. */
  cleared: number;
  found: number;
}

/** Ask a bisect's group, at the cost of one of the syncs the group being searched has left. */
function askBisect(run: PlaceholderRun, group: PlaceholderAsk[]): Promise<boolean> {
  run.left--;
  return askPlaceholders(run, group).then((answered) => {
    if (answered) run.cleared += group.length;
    return answered;
  });
}

/**
 * How many suspects the next probe asks. The first is half (one refuser among n costs about log2(n) syncs);
 * once refusers have been found the probe is the average gap between them, so a group that is DENSE in refusers
 * is not halved from the top for every one of them (50 refusers among 250 placeholders cost 8 syncs each).
 */
function probeSize(run: PlaceholderRun, suspects: number): number {
  const half = Math.ceil(suspects / 2);
  if (!run.found) return half;
  return Math.min(half, Math.max(1, Math.floor((run.cleared + run.found) / run.found)));
}

const placeholderName = (shape: PowerPoint.Shape): string => String(loadedValue(() => shape.name) ?? "");

/** Drop, from `list`, the placeholders named like one already found refusing: they hold no nonce we can read, like it. */
function skipRefuserNames(run: PlaceholderRun, list: PlaceholderAsk[]): PlaceholderAsk[] {
  if (!run.refuserNames.size) return list;
  return list.filter(({ slide, shape }) => {
    if (!run.refuserNames.has(placeholderName(shape))) return true;
    slide.placeholderDraws.push({ state: "none" });
    return false;
  });
}

/** Ask one group's draw tags in one sync: true when answered (and recorded), false when the host rejected it. */
async function askPlaceholders(run: PlaceholderRun, group: PlaceholderAsk[]): Promise<boolean> {
  const asked = group.map(({ slide, shape }) => {
    const tag = shape.tags.getItemOrNullObject(CHART_DRAW_TAG);
    tag.load("value");
    slide.read.push(tag);
    return { slide, tag };
  });
  try {
    await bareSync(
      run.context,
      Math.max(1, run.deadline - Date.now()),
      "reading the draw tags of slides' placeholders",
    );
  } catch (err) {
    trace("update", "a placeholder would not answer a tag read — looking for the one that will not", {
      error: errorText(err),
      asked: group.length,
    });
    return false;
  }
  for (const a of asked) a.slide.placeholderDraws.push(readDraw(a.tag));
  return true;
}

/**
 * Find the refusers in a group whose whole read was rejected.
 *
 * Only the first half of the suspects is asked each time: answered, the refuser is in the other half;
 * rejected, it is in this one, and the other half is set aside UNASKED and read together with every
 * other such remainder in one sync at the end (a second refuser rejects that read and is searched
 * for the same way). One refuser among n costs about log2(n) + 2 syncs. The suspect left at the end
 * is ASKED ALONE before it is judged: when the others answered, it was only inferred to be the refuser,
 * and a rejection with no refuser in it (a read too big for the host, a transient failure) would
 * otherwise hide a readable nonce holder behind it. A placeholder rejected alone is the #6237 refuser
 * and holds no nonce. The syncs are bounded twice: by the deadline of the whole read and by this
 * read's `MAX_BISECT_SYNCS` (every group is asked whatever the search of an earlier one spent, so a
 * hostile group costs a later one its search and never its read). Whatever
 * either bound leaves unasked goes to `run.unread`, which fails its slide closed: never "no nonce".
 */
async function findRefusers(run: PlaceholderRun, group: PlaceholderAsk[]): Promise<void> {
  let suspects = group;
  let rest: PlaceholderAsk[] = [];
  let rejectedAlone = group.length === 1; // the read that held only it was the one rejected
  while (suspects.length > 1) {
    if (!canAsk(run)) {
      run.unread.push(...suspects, ...rest);
      return;
    }
    const size = probeSize(run, suspects.length);
    const first = suspects.slice(0, size);
    if (await askBisect(run, first)) {
      suspects = suspects.slice(size);
      rejectedAlone = false;
    } else {
      rest.push(...suspects.slice(size));
      suspects = first;
      rejectedAlone = first.length === 1;
    }
  }
  if (!rejectedAlone && !canAsk(run)) run.unread.push(...suspects);
  else if (rejectedAlone || !(await askBisect(run, suspects))) markRefusers(run, suspects);
  rest = skipRefuserNames(run, rest);
  if (!rest.length) return;
  if (!canAsk(run)) {
    run.unread.push(...rest);
    return;
  }
  if (!(await askBisect(run, rest))) await findRefusers(run, rest);
}

/** Record placeholders rejected alone: no nonce we can see, and the same-named ones of other slides need no search. */
function markRefusers(run: PlaceholderRun, refusers: PlaceholderAsk[]): void {
  run.found += refusers.length;
  for (const { slide, shape } of refusers) {
    slide.placeholderDraws.push({ state: "none" });
    if (placeholderName(shape)) run.refuserNames.add(placeholderName(shape));
  }
}

/** Whether the deadline of the whole placeholder read AND the read's bisecting syncs allow one more. */
function canAsk(run: PlaceholderRun): boolean {
  return run.left > 0 && run.deadline - Date.now() > 0;
}

/**
 * What a draw tag says about the nonce its shape holds.
 *
 * `failed`: the host did not answer (a null-object flag or value that did not load): the
 * shape might hold anything, so the answer must fail closed. `none`: the host answered and
 * the shape holds no nonce (no such tag, or an EMPTY one: an empty string is no nonce, and
 * treating it as a failed read let one hostile shape with `POWERCHART_DRAW=""` poison every
 * chart on its slide). `nonce`: the value held.
 */
type DrawRead = { state: "failed" } | { state: "none" } | { state: "nonce"; value: string };

function readDraw(tag: { isNullObject: boolean; value: string }): DrawRead {
  const gone = loadedValue(() => tag.isNullObject);
  if (gone === undefined) return { state: "failed" };
  if (gone) return { state: "none" };
  const value = loadedValue(() => tag.value);
  if (typeof value !== "string") return { state: "failed" };
  return value ? { state: "nonce", value } : { state: "none" };
}

/**
 * The updated anchors whose draw nonce any other shape on the slide holds.
 *
 * A shape whose draw tag the host would not answer for might hold it, so it counts: the
 * answer fails closed, and it is those charts' nonce-owned parts that are left alone. A
 * shape that answers with no nonce (absent or empty) holds none and counts for nothing.
 * Every tag is read once and the nonces are counted in one map, so the cost is linear in
 * the shapes on the slide however many charts it holds.
 */
function sharedNonces(slide: SlideClaims): Set<string> {
  const shared = new Set<string>();
  const others = [
    ...[...slide.drawsOfOthers].map(([id, tag]): DrawRead =>
      slide.unreadDraws.has(id) ? { state: "failed" } : readDraw(tag),
    ),
    ...slide.placeholderDraws,
  ];
  const silent = others.some((o) => o.state === "failed");
  const count = new Map<string, number>();
  const bump = (v: string) => count.set(v, (count.get(v) ?? 0) + 1);
  for (const o of others) if (o.state === "nonce") bump(o.value);
  const mine = new Map<string, string>();
  for (const [anchorId, tag] of slide.draws) {
    const r = slide.unreadDraws.has(anchorId) ? ({ state: "failed" } as DrawRead) : readDraw(tag);
    if (r.state !== "nonce") continue; // no nonce held: nothing is "mine" either
    mine.set(anchorId, r.value);
    bump(r.value);
  }
  // A nonce counted more than once is held by two shapes: the anchor's own makes one.
  for (const [anchorId, value] of mine) {
    if (silent || (count.get(value) ?? 0) > 1) {
      shared.add(anchorId);
      trace("update", "a chart's draw nonce is held by another shape on the slide — its parts are not proven its own", {
        slideId: slide.slideId,
        shapeId: anchorId,
      });
    }
  }
  return shared;
}

/** Every chart's standing against its slide's index, asked once: the walk is budgeted, so it is spent in one place. */
function collectClaims<E extends NamedEntry>(
  slides: SlideClaims[],
  bySlide: Map<string, E[]>,
  idSets: Map<E, Set<string>>,
): Map<E, ClaimsAgainst> {
  const claims = new Map<E, ClaimsAgainst>();
  for (const slide of slides) {
    if (slide.index.exhausted) continue;
    for (const e of bySlide.get(slide.slideId)!)
      claims.set(e, claimsAgainst(e.it.target.shapeId, idSets.get(e)!, slide.index));
  }
  return claims;
}

type Owner = { kind: "mine" } | { kind: "other"; by: string } | { kind: "none" } | { kind: "unknown" };

/**
 * Whose the listed shape says it is: this chart's, another's (named), none yet, or unknown.
 *
 * "Mine" takes both halves: the owner is `<anchor id>:<the nonce the anchor holds now>`.
 * An owner that names this id with another nonce, or with the anchor holding none, is
 * another draw's (a deleted chart's, whose id this one holds), and so is not mine. A bare
 * id is what a build before nonces wrote: when it names this chart and the anchor holds NO
 * nonce it is "mine" (`bareOwner`); beside a nonce it is no proof and is judged like a part with
 * no owner (by its name and the claims on it). It is another chart's when it names another.
 */
function ownerOf(slide: SlideClaims, id: string, anchorId: string): Owner {
  const tag = slide.owners.get(id);
  if (!tag || slide.unreadOwners.has(id)) return { kind: "unknown" };
  const gone = loadedValue(() => tag.isNullObject);
  if (gone === undefined) return { kind: "unknown" };
  if (gone) return { kind: "none" };
  const value = tagValue(tag);
  if (value === undefined) return { kind: "unknown" };
  if (value === anchorId) return bareOwner(slide, anchorId);
  const colon = value.indexOf(":");
  if (colon < 0 || value.slice(0, colon) !== anchorId) return { kind: "other", by: value };
  const draw = slide.draws.get(anchorId);
  if (!draw || slide.unreadDraws.has(anchorId)) return { kind: "unknown" };
  const held = loadedValue(() => draw.isNullObject);
  if (held === undefined) return { kind: "unknown" };
  if (held) return { kind: "other", by: value };
  const nonce = tagValue(draw);
  if (nonce === undefined) return { kind: "unknown" };
  if (value.slice(colon + 1) !== nonce) return { kind: "other", by: value };
  // The nonce is readable deck content: another shape holding it too is no proof (a copy, or a forgery).
  return slide.sharedNonce.has(anchorId) ? { kind: "unknown" } : { kind: "mine" };
}

/**
 * A part whose owner is the bare anchor id, which is what the build before nonces wrote.
 *
 * On an anchor that holds NO draw nonce the bare id is the proof it always was: the part names
 * this very anchor (a Ctrl+D copy has another id, so it never matches), and the original keeps
 * deleting its own parts after an ordinary copy. On an anchor that holds a nonce a bare id is
 * no proof (this build never writes one beside a nonce) and the part is judged by name and claims.
 * Residual, as it was before nonces: a freed id plus a bare owner can be taken by a forger.
 */
function bareOwner(slide: SlideClaims, anchorId: string): Owner {
  const draw = slide.draws.get(anchorId);
  const held = draw && !slide.unreadDraws.has(anchorId) ? loadedValue(() => draw.isNullObject) : undefined;
  if (held === undefined) return { kind: "unknown" };
  return held ? { kind: "mine" } : { kind: "none" };
}

/** Add to the chart's set in a verdict map. */
function note<E>(map: Map<E, Set<string>>, e: E, id: string): void {
  const set = map.get(e) ?? new Set<string>();
  set.add(id);
  map.set(e, set);
}

/** Decide one chart's listed parts against its slide. */
function judgeChart<E extends NamedEntry>(
  e: E,
  mine: ReadonlySet<string>,
  slide: SlideClaims,
  claims: ClaimsAgainst | undefined,
  verdict: PartsVerdict<E>,
): void {
  const own = e.it.target.shapeId;
  const detail = { slideId: slide.slideId, shapeId: own, of: e.it.target.partIds!.length };
  const { leave, owned, another } = verdict;
  // What the older rules (for a part with no owner tag) can say, and what stops them.
  const identical = !slide.index.exhausted && !!claims && !claims.unknown && claims.identical.length > 0;
  const unread = slide.index.exhausted || !claims || claims.unknown;
  let otherOwner: string | undefined;
  let strangers = 0;
  let overlapped = 0;
  let sharedLegacy = 0;
  for (const id of mine) {
    const config = slide.configs.get(id);
    // Another chart's anchor is never a part, whatever it says of itself.
    if (config && loadedValue(() => config.isNullObject) === false) {
      note(leave, e, id);
      note(another, e, id);
      trace("update", "a chart's parts list names another chart's anchor — leaving it alone", {
        ...detail,
        anchor: id,
      });
      continue;
    }
    const who = ownerOf(slide, id, own);
    if (who.kind === "mine") note(owned, e, id);
    else if (who.kind === "other") {
      note(leave, e, id);
      note(another, e, id);
      otherOwner ??= who.by;
    } else if (who.kind === "unknown") {
      note(leave, e, id);
      strangers++;
    } else if (unread || identical) {
      note(leave, e, id);
      sharedLegacy++;
    } else if (claims!.overlap.has(id)) {
      note(leave, e, id);
      overlapped++;
    }
  }
  if (otherOwner || sharedLegacy)
    trace("update", "a chart's parts list names shapes another chart on the slide names too — leaving them alone", {
      ...detail,
      // The owner is `<anchor id>:<nonce>`; the trace names the chart, not the nonce.
      alsoNamedBy: otherOwner?.split(":")[0] ?? claims?.identical[0],
      shared: mine.size,
    });
  if (strangers)
    trace("update", "a listed part would not say whose it is — leaving it alone", { ...detail, strangers });
  if (unread && sharedLegacy)
    trace(
      "update",
      "a slide's parts tags are too tangled to rule on — leaving the parts without an owner alone",
      detail,
    );
  if (overlapped)
    trace("update", "a chart's parts list overlaps another's without being a copy — leaving the shared ids alone", {
      ...detail,
      alsoNamedBy: claims?.firstOther,
      shared: overlapped,
    });
}
