/**
 * Which of an update's listed parts are the updated chart's to rewrite or delete.
 *
 * An ungrouped chart's identity is its parts tag: the anchor lists the ids of the chart's other shapes and the update
 * treats whatever it finds there as the chart. A deck we did not write can put any tag on its own shapes: a forged list
 * naming a neighbour's parts, a Ctrl+D copy whose tag is the original's verbatim, a list that overlaps another's.
 *
 * THE PARTS SAY WHOSE THEY ARE. Every part this build draws carries `POWERCHART_OWNER`: the id of the anchor that drew
 * it and that anchor's draw nonce (`owner-tags.ts`). A forger cannot write a tag on its victim's shapes, so a listed
 * part is the updating chart's to delete only when its owner IS the anchor's id and the nonce the anchor holds now (an
 * id can be reused after a delete, a nonce is new for every draw). A Ctrl+D copy has a new anchor id and its parts' tags
 * name the original: the original deletes its own parts, the copy deletes none of the original's. Cut and paste changes
 * the ids, so the owner no longer matches: strays, never a wrong delete.
 *
 * A NONCE ANOTHER SHAPE HOLDS IS NO PROOF. The nonce is deck content and a copy carries it, so the claims sync reads the
 * draw tag of every shape on the slide (`sharedNonces`; an absent or empty tag holds no nonce, only a failed read is
 * silent). An updating anchor whose nonce any other shape holds, or whose neighbours would not answer, has its
 * nonce-owned parts left alone (strays); the redraw mints a fresh nonce.
 *
 * PLACEHOLDERS ARE READ TOO, though every other sweep skips them (office-js#6237: the web's date placeholder rejects any
 * call addressed to it, a tag read included, and with it the whole sync). Only their draw tag is read, after the claims
 * sync (`readPlaceholderDraws`), in syncs of at most 200. Placeholders carrying one of PowerPoint's default furniture
 * names (`isFurniturePlaceholder`; "Date Placeholder 3", Danish "Pladsholder til dato 3", ...) are not asked and count
 * as holding no nonce. A refuser the name does not give away (another language, a renamed shape) rejects its read and is
 * bisected to; the name it is found under spares every same-named placeholder of the other slides. A name that only
 * STARTS like furniture ("Footer notes") is read. RESIDUAL: a readable placeholder named exactly like default furniture
 * is not read.
 * Two things leave a placeholder unread and they are judged differently: one the host rejects ALONE counts as holding no
 * nonce (failing closed would leave strays on every update of a web deck with Header & Footer), but one left unasked
 * because the deadline or `MAX_BISECT_SYNCS` ran out is unknown, and its slide FAILS CLOSED. RESIDUAL: such a
 * placeholder can hold a copied nonce unseen. Placeholders stay out of the parts index, the owner and config reads and
 * `byId`.
 *
 * A BARE-ID OWNER is what the build before nonces wrote. On an anchor holding no nonce it is the proof it was (the part
 * names this anchor; a copy has another id). Residual: a freed id plus a bare owner can be taken.
 *
 * A PART WITH NO OWNER TAG was drawn by an older build (or its write was refused: `owner-tags.ts`). It falls back to: a
 * chart whose list no other shape names, and whose shapes carry an engine-style name (`part-evidence.ts`). An IDENTICAL
 * list shared with any other chart deletes nothing (a copy and a forgery cannot be told apart by the shapes, and
 * geometry is no proof), and a list that overlaps another's without being identical loses the shared ids. The next
 * redraw writes owners.
 *
 * The legacy rules read every other shape's parts tag into one inverted index per slide (`parts-claims.ts`), and none
 * at all when no chart has a parts list. The owner tags ride the same syncs, so owners cost no more reads than the
 * slide's own shapes. The index is budgeted in ids and characters (`parts-claims.ts`); a slide past the budget rules out
 * nothing, so its legacy parts are left alone. Owner tags are not behind that budget.
 *
 * WHAT STAYS IS SAID. `PartsVerdict.another` is the part of `leave` that provably belongs to another chart; the rest of
 * what an update kept is reported as `leftKept` (`shapesKeptOnTheSlide`).
 *
 * FAILS CLOSED. A read that throws (a refused sync, the batch deadline) and a slide the host would not list leave the
 * question unanswered, and that is not "nobody names these parts": every chart whose answer is missing is treated as
 * FOREIGN, so its parts are neither rewritten nor deleted and only the anchor is redrawn. An owner tag the host would
 * not answer for leaves THAT part alone. The cost is a stray; the alternative was deleting another chart's shapes.
 */
import { trace } from "../core/trace";
import {
  CHART_DRAW_TAG,
  CHART_OWNER_TAG,
  CHART_PARTS_TAG,
  CHART_TAG,
  isFurniturePlaceholder,
  isPlaceholderShape,
  MAX_NONCE_TAG_CHARS,
  partIdsOf,
} from "./chart-tags";
import { bareSync, boundedSync } from "./host-deadline";
import { BATCH_TIMEOUT_MS } from "./host-timing";
import { errorText } from "./office-error-text";
import { loadedItems, loadedValue, tagValue, untrack } from "./office-proxy-read";
import {
  buildClaimIndex,
  claimsAgainst,
  MAX_CLAIM_CHARS_PER_SLIDE,
  type ClaimIndex,
  type ClaimsAgainst,
} from "./parts-claims";
import type { EditTarget } from "./render-types";
import { appendTo, pushAll } from "../core/agg";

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
  for (const e of listed) appendTo(bySlide, e.it.target.slideId, e);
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
 * the first that did not. A hostile deck can still put ordinary shapes first and then this many shapes of 32 MiB tags:
 * one bounded batch.
 */
export const CLAIM_SHAPES_PER_SYNC_MAX = 64;
const CLAIM_SMALL_BYTES = 4 * 1024;

/**
 * The flat part of the syncs the claims read may spend on tag TEXT, for all its slides together (`claimValueSyncs` adds one per
 * `CLAIM_SHAPES_PER_SYNC_MAX` anchors and listed parts' owners). What is left unasked is not read:
 * its slide fails closed (its charts' parts are left where they are), as a tag past a slide's byte budget does.
 */
export const MAX_CLAIM_VALUE_SYNCS = 40;

/** The most tag text, in characters, the claims read receives in all (a slide is held to `MAX_CLAIM_CHARS_PER_SLIDE`). */
export const MAX_CLAIM_CHARS_PER_RUN = 4 * MAX_CLAIM_CHARS_PER_SLIDE;

export { MAX_NONCE_TAG_CHARS };

/**
 * The syncs the claims read may spend on tag text: `MAX_CLAIM_VALUE_SYNCS`, and one more per `CLAIM_SHAPES_PER_SYNC_MAX`
 * anchors and listed parts' owners. Owners scale with the charts' parts (50 charts of 60 parts are 3,000 tags), so a
 * flat cap left old parts on the slides. Every OTHER shape's tags stay under the flat cap, since a hostile deck
 * multiplies shapes; the byte budgets bound a read of tags that are not ordinary.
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
 * Every tag text goes through the batches below, anchors first, then the listed parts' owners, then every other shape in
 * slide order: a batch of `CLAIM_SHAPES_PER_SYNC` shapes that ramps while the tags are ordinary, charged to its slide
 * AND to `MAX_CLAIM_CHARS_PER_RUN`, and at most `claimValueSyncs(items)` syncs in all. What is left is NOT asked and
 * counts as unreadable (`ClaimAsk.unread`, `SlideClaims.unreadOwners`, `unreadDraws`), so its slide fails closed: its
 * charts' parts are left where they are. An owner or draw tag past `MAX_NONCE_TAG_CHARS` is unusable the same way.
 */
async function readClaimValues(
  context: PowerPoint.RequestContext,
  slides: SlideClaims[],
  asked: ClaimAsk[],
): Promise<void> {
  const items = claimValueItems(slides, asked);
  const spent = new Map<SlideClaims, number>();
  let left = MAX_CLAIM_CHARS_PER_RUN;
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
      if (syncs <= 0 || left <= 0 || (spent.get(it.slide) ?? 0) > MAX_CLAIM_CHARS_PER_SLIDE) {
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
      if (it.capped.some((t) => (tagValue(t)?.length ?? 0) > MAX_NONCE_TAG_CHARS)) it.unusable();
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

/** Reads the whole batch in a listing sync, a key sync, then the tag text in ramped batches (`readClaimValues`). */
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
    // EVERY shape has its parts tag read, whatever any list says: a list is the one thing a hostile deck controls, and
    // skipping the shapes it names would let it hide a victim's anchor from the comparison. A chart is skipped against
    // ITSELF only (`claimsAgainst`).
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
      // Not a placeholder's, in THIS sync (`isPlaceholderShape`): one rejecting it fails the sync, and the catch would
      // answer "nobody else names these parts". Their draw tag is read afterwards (`readPlaceholderDraws`).
      if (isPlaceholderShape(shape)) {
        slide.placeholders.push(shape);
        continue;
      }
      const id = loadedValue(() => shape.id);
      if (typeof id !== "string") continue;
      slide.byId.set(id, shape);
      if (listedBy.has(id)) {
        // A listed id that is itself a chart's anchor (it has a config tag) is another chart, never this chart's part
        // (`leave`). Only whether it is there is asked.
        const config = keyOf(shape, CHART_TAG);
        slide.configs.set(id, config);
        // And who drew it, which is what makes a listed part deletable.
        const owner = keyOf(shape, CHART_OWNER_TAG);
        slide.owners.set(id, owner);
        slide.read.push(owner);
      }
      // The draw tag of EVERY shape: a copy carries the nonce, so an anchor whose nonce a second shape holds cannot
      // prove it drew its parts. An updated anchor's own is the nonce it holds NOW, read before the redraw replaces it.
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
 * The most syncs ONE placeholder read spends hunting for refusers, all rejected groups together. A refuser costs about
 * log2(n) + 2 once per distinct NAME (the name then spares every same-named placeholder). Measured: with no cap, 200
 * refusers named one each cost 1,390 syncs and 45 s; a cap of 40 failed a German or French web deck, whose three
 * furniture names are unknown to us, on every slide past the first group. What the budget leaves unread fails its slide
 * closed, never reads as "no nonce".
 */
export const MAX_BISECT_SYNCS = 300;

interface PlaceholderAsk {
  slide: SlideClaims;
  shape: PowerPoint.Shape;
}

/**
 * Read the draw tag of every placeholder, apart from the sweep that skips them.
 *
 * Every other sweep skips placeholders because the web's date one rejects ANY call addressed to it and takes the whole
 * sync with it (`isPlaceholderShape`). But a placeholder in a deck we did not write can hold a chart's draw nonce, which
 * is what `sharedNonces` counts. So the tags are read here in syncs of at most `PLACEHOLDERS_PER_SYNC`; a rejected sync
 * is bisected to find the refusers, inside ONE `BATCH_TIMEOUT_MS` for the whole read. Furniture-named placeholders are
 * not asked and, like one rejected even alone, count as holding no nonce. Any not yet read when the syncs or the time
 * run out are unknown and fail their slide closed.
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
  // Date, footer and slide-number placeholders are the known refusers and are not asked: bisecting for them slide by
  // slide spent the whole budget on the first slides and failed every other slide closed. They count as holding no nonce.
  const askable = everyone.filter(({ slide, shape }) => {
    if (!isFurniturePlaceholder(shape)) return true;
    slide.placeholderDraws.push({ state: "none" });
    return false;
  });
  // EVERY group is asked, in order, whatever an earlier group's refusers cost: asking is never counted against the
  // budget. A rejected group is searched AT ONCE so the names found refusing spare every later group.
  for (let at = 0; at < askable.length; at += PLACEHOLDERS_PER_SYNC) {
    const group = skipRefuserNames(run, askable.slice(at, at + PLACEHOLDERS_PER_SYNC));
    if (!group.length) continue;
    if (run.deadline - Date.now() <= 0) pushAll(run.unread, group);
    else if (!(await askPlaceholders(run, group))) await findRefusers(run, group);
  }
  // Groups the budget or the deadline left unasked fail their slide closed: they may hold a readable nonce as well as a
  // refuser.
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
 * How many suspects the next probe asks: half at first (one refuser among n costs about log2(n) syncs); once refusers
 * have been found, the average gap between them, so a group dense in refusers is not halved from the top for each.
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
 * Only the first part of the suspects is asked each time: answered, the refuser is in the rest; rejected, it is in this
 * part, and the rest is set aside UNASKED and read together with every other remainder in one sync at the end. The
 * suspect left at the end is ASKED ALONE before it is judged, since a rejection with no refuser in it (a read too big
 * for the host, a transient failure) would otherwise hide a readable nonce holder. A placeholder rejected alone is the
 * #6237 refuser and holds no nonce. Whatever the deadline or `MAX_BISECT_SYNCS` leaves unasked goes to `run.unread`,
 * which fails its slide closed: never "no nonce".
 */
async function findRefusers(run: PlaceholderRun, group: PlaceholderAsk[]): Promise<void> {
  let suspects = group;
  let rest: PlaceholderAsk[] = [];
  let rejectedAlone = group.length === 1; // the read that held only it was the one rejected
  while (suspects.length > 1) {
    if (!canAsk(run)) {
      pushAll(run.unread, suspects);
      pushAll(run.unread, rest);
      return;
    }
    const size = probeSize(run, suspects.length);
    const first = suspects.slice(0, size);
    if (await askBisect(run, first)) {
      suspects = suspects.slice(size);
      rejectedAlone = false;
    } else {
      pushAll(rest, suspects.slice(size));
      suspects = first;
      rejectedAlone = first.length === 1;
    }
  }
  if (!rejectedAlone && !canAsk(run)) pushAll(run.unread, suspects);
  else if (rejectedAlone || !(await askBisect(run, suspects))) markRefusers(run, suspects);
  rest = skipRefuserNames(run, rest);
  if (!rest.length) return;
  if (!canAsk(run)) {
    pushAll(run.unread, rest);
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
 * `failed`: the host did not answer, so the shape might hold anything and the answer fails closed. `none`: the host
 * answered and the shape holds no nonce (no such tag, or an EMPTY one: treating an empty value as a failed read let one
 * hostile shape with `POWERCHART_DRAW=""` poison every chart on its slide). `nonce`: the value held.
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
 * A shape whose draw tag the host would not answer for might hold it, so it counts and the answer fails closed. Every
 * tag is read once and the nonces are counted in one map.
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
 * "Mine" takes both halves: the owner is `<anchor id>:<the nonce the anchor holds now>`. An owner naming this id with
 * another nonce, or with the anchor holding none, is another draw's (a deleted chart's whose id this one holds). A bare
 * id is "mine" only when the anchor holds NO nonce (`bareOwner`); beside a nonce it is no proof and is judged like a
 * part with no owner. It is another chart's when it names another.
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
 * On an anchor holding NO draw nonce it is the proof it always was (a Ctrl+D copy has another id). On an anchor holding
 * a nonce it is no proof (this build never writes one beside a nonce) and the part is judged by name and claims.
 * Residual: a freed id plus a bare owner can be taken by a forger.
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
