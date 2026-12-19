/**
 * Which of an update's ungrouped charts name parts that another shape on the slide names too.
 *
 * Split out of `update-chart.ts`; the index and the evidence it reads are pure
 * and live in `parts-claims.ts`.
 */
import type { Scene } from "../core/scene";
import { trace } from "../core/trace";
import type { ChartConfig } from "../core/types";
import { CHART_PARTS_TAG, CHART_TAG, configTagValue, isPlaceholderShape, partIdsOf } from "./chart-tags";
import { buildStoredScene } from "./scene-limit";
import { boundedSync } from "./host-deadline";
import { errorText } from "./office-error-text";
import { isLive, loadedItems, loadedValue, tagValue, untrack } from "./office-proxy-read";
import {
  buildClaimIndex,
  claimsAgainst,
  type ClaimIndex,
  type ClaimsAgainst,
  type Placed,
  partsFitScene,
} from "./parts-claims";
import type { EditTarget } from "./render-types";

/** What `partsNamedByAnotherChart` reads off an entry: its target, and the shapes and config it was resolved with. */
export interface NamedEntry {
  it: { target: EditTarget };
  old?: PowerPoint.Shape;
  parts?: PowerPoint.Shape[];
  wasConfig?: PowerPoint.Tag;
}

/** The shapes an entry's update read back from a slide's own collection when a by-id lookup was refused. */
export type RecoveredShapes<E> = ReadonlyMap<E, { shape: PowerPoint.Shape; parts: (PowerPoint.Shape | undefined)[] }>;

/**
 * Which of these ungrouped charts name parts that ANOTHER chart on the slide
 * names too — and so are not theirs to rewrite or delete.
 *
 * An ungrouped chart's identity is its parts tag: the anchor carries the ids of
 * the chart's other shapes, and the update resolves them on the slide and treats
 * whatever it finds as the chart. That is only true while the tag is on the
 * shape that drew them. The tag survives a copy (desktop keeps shape tags, and
 * `partIdsOf` says it travels into other decks), and a same-slide duplicate —
 * Ctrl+D, or copy and paste — gives the copy NEW shape ids and the ORIGINAL's
 * parts tag. Every id in it then resolves to a live shape of the original, and
 * the copy's update wrote its changed nodes onto the original's bars (leaving
 * the original a bar short and the copy two bars deep), or on a redraw deleted
 * all twenty-three of the original's parts and stranded the copy's own under
 * the new drawing.
 *
 * NOTHING ELSE ON THE SHAPES CAN SAY SO. The parts carry no tag of their own, and
 * the copy's anchor tag is a verbatim copy of the original's — fingerprint,
 * origin and all. The only evidence is that a SECOND shape on the slide names the
 * same ids, so that is what is read: the parts tag of EVERY top-level shape on the
 * slide (a chart is never compared with itself, and no list exempts a shape: a
 * list is what a hostile deck controls), two syncs for the whole batch and none at
 * all when no chart in it has a parts list (a grouped chart has none, and is not
 * exposed — its members are read off the group).
 *
 * THE OWNER IS THE CHART THE SHAPES WERE DRAWN FOR — of two IDENTICAL lists. Two
 * shapes with the SAME parts list are a chart and its copy, or a chart and a
 * forgery of it, and which is which is not in either tag. It used to be the lower
 * id (a shape added to a slide is given an id above those already on it), and
 * that is exactly what a forgery arranges: a hostile older anchor copying a newer
 * chart's list owned it, and its update deleted the real chart's parts. What the
 * shapes can say is where they are. A part is drawn at its node's place relative
 * to the chart's anchor, so the chart whose own stored scene finds the listed
 * shapes around ITS anchor is the one they were drawn for (`partsFitScene`), and
 * a copy whose anchor has moved on, or a forgery anywhere else, does not.
 *
 * THAT IS ONE HALF OF THE RULE, because the claimant writes its own scene. A's
 * config tag is A's to write, and a config that is B's plus gridlines draws every
 * named node where B's does and its FIRST node elsewhere, so an anchor dragged to
 * match fits B's shapes to A's scene exactly. The other half is the peers': A owns
 * an identical list only if A's parts fit A's stored scene AND NO PEER SHARING THE
 * LIST FITS ITS OWN (`ownsIdenticalList`). A real Ctrl+D copy is offset from the
 * shapes it names, so it does not fit its own scene and the original owns; a
 * forgery's victim does fit its own, so the forger is refused. A peer whose config
 * tag could not be read, or that the budget did not reach, counts as fitting: what
 * is not known blocks. A chart that cannot show it (a host that read no geometry,
 * a config that will not build, a copy pasted exactly over its original, which
 * fits its own scene as well as the original does) has its list dropped, like the
 * other: a stray under a redraw is a visible, fixable outcome, and a wrong delete
 * of someone else's chart is neither (the rule `confirmedParts` already states).
 * When nobody qualifies, nothing is deleted.
 *
 * A list that overlaps another's WITHOUT being identical is not a copy (a copy's
 * tag is verbatim), so there is no older owner: the shared ids come out of the
 * delete set of every chart that lists them, and each chart keeps the rest. A
 * hostile chart A listing some of victim B's parts used to win them by having
 * the lower id.
 *
 * A chart whose list is dropped is updated with the anchor alone — redrawn, with
 * its own parts left where they are, because nothing can say which they are. It
 * costs the copy a clean edit; it cannot cost the original a shape.
 *
 * BOUNDED: every shape's tag is read into one index per slide (`parts-claims.ts`)
 * and a chart is judged from its own list, so a deck where every shape lists
 * every id costs a parse and not shapes x charts x list. A slide whose tags name
 * more ids than the budget, or whose tags are longer in all than the byte budget
 * (`MAX_CLAIM_BYTES_PER_SLIDE`: a 2 MiB tag naming one id costs a parse and no ids),
 * is not read to the end and rules out nothing: its charts keep their parts,
 * redrawing the anchor alone. A third sync, only when
 * some chart has an identical-list peer, reads those peers' config tags (at most
 * `MAX_PEER_CONFIGS` a slide; the rest count as fitting).
 *
 * FAILS CLOSED. A read that throws (a refused sync, the batch deadline a slide
 * full of heavy decoy tags can cause) and a slide the host would not list both
 * leave the question unanswered, and an unanswered question is not "nobody names
 * these parts": every chart whose answer is missing is treated as FOREIGN, so
 * its parts are neither rewritten in place nor deleted by a redraw and only the
 * anchor is redrawn. The cost is a stray under a redraw on a host that is
 * failing anyway; the alternative was deleting another chart's shapes.
 */
export async function partsNamedByAnotherChart<E extends NamedEntry>(
  context: PowerPoint.RequestContext,
  entries: E[],
  recovered: RecoveredShapes<E> = new Map(),
): Promise<{ foreign: Set<E>; anchors: Map<E, Set<string>> }> {
  const foreign = new Set<E>();
  const anchors = new Map<E, Set<string>>();
  const listed = entries.filter((e) => e.it.target.partIds?.length && e.it.target.shapeId);
  if (!listed.length) return { foreign, anchors };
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
    await readPeerConfigs(context, slides, claims);
    for (const slide of slides) {
      const charts = bySlide.get(slide.slideId)!;
      for (const [id, config] of slide.configs) {
        if (loadedValue(() => config.isNullObject) !== false) continue;
        for (const e of charts) {
          if (id === e.it.target.shapeId || !idSets.get(e)!.has(id)) continue;
          anchors.set(e, (anchors.get(e) ?? new Set<string>()).add(id));
          trace("update", "a chart's parts list names another chart's anchor — leaving it alone", {
            slideId: slide.slideId,
            shapeId: e.it.target.shapeId,
            anchor: id,
          });
        }
        untrack(config);
      }
      for (const e of charts) judgeChart(e, idSets.get(e)!, slide, claims.get(e), recovered.get(e), foreign, anchors);
      for (const p of [...slide.read, ...slide.peerConfigs.values()]) untrack(p);
    }
  } catch (err) {
    trace("update", "could not ask who else names a chart's parts", { error: errorText(err) });
    // Unanswered is not "nobody": every listed chart keeps its parts.
    for (const e of listed) foreign.add(e);
  }
  return { foreign, anchors };
}

/** One slide, read: every shape's parts tag in an index, the shapes by id, and the config tags of the shapes some list names. */
interface SlideClaims {
  slideId: string;
  index: ClaimIndex;
  byId: Map<string, PowerPoint.Shape>;
  configs: Map<string, PowerPoint.Tag>;
  /** The config tags of the shapes that share a chart's identical list: what each would draw is what it is judged on. */
  peerConfigs: Map<string, PowerPoint.Tag>;
  read: PowerPoint.Tag[];
}

/** Two syncs for the whole batch: list the slides, then read the parts tag of EVERY shape on each. */
async function readSlideClaims<E extends NamedEntry>(
  context: PowerPoint.RequestContext,
  bySlide: Map<string, E[]>,
): Promise<SlideClaims[]> {
  const reads = [...bySlide.keys()].map((slideId) => {
    const shapes = context.presentation.slides.getItemOrNullObject(slideId).shapes;
    // The left and top ride along: they are the evidence an identical list is judged on.
    shapes.load("items/id,items/type,items/left,items/top");
    return { slideId, shapes };
  });
  await boundedSync(context, "listing a slide whose charts name their parts");
  const slides: SlideClaims[] = [];
  const asked: { slide: SlideClaims; id: string; parts: PowerPoint.Tag }[] = [];
  for (const { slideId, shapes } of reads) {
    const items = loadedItems(shapes);
    if (!items) continue;
    // EVERY shape on the slide has its parts tag read, whatever any list says.
    // This used to skip the shapes the updated charts' lists NAMED (they were
    // "ours"), and a list is the one thing a hostile deck controls: naming
    // victim B's anchor id kept B's tag from being read, the comparison
    // never ran, and B's parts were deleted. A chart is skipped against ITSELF
    // only (`claimsAgainst`), which is the only exemption there is.
    const listedBy = new Set(bySlide.get(slideId)!.flatMap((e) => e.it.target.partIds ?? []));
    const slide: SlideClaims = {
      slideId,
      index: undefined as unknown as ClaimIndex,
      byId: new Map(),
      configs: new Map(),
      peerConfigs: new Map(),
      read: [],
    };
    for (const shape of items) {
      const id = loadedValue(() => shape.id);
      if (typeof id !== "string") continue;
      // Not a placeholder's: see `isPlaceholderShape`. One on the slide
      // rejected this sync, the catch answered "nobody else names these
      // parts", and an edit of a Ctrl+D copy wrote over the original.
      if (isPlaceholderShape(shape)) continue;
      slide.byId.set(id, shape);
      // A listed id that is ITSELF a chart's anchor (it carries a config tag)
      // is another chart, never this chart's part: see `anchors`.
      if (listedBy.has(id)) {
        const config = shape.tags.getItemOrNullObject(CHART_TAG);
        config.load("value");
        slide.configs.set(id, config);
      }
      const parts = shape.tags.getItemOrNullObject(CHART_PARTS_TAG);
      parts.load("value");
      asked.push({ slide, id, parts });
      slide.read.push(parts);
    }
    slides.push(slide);
  }
  await boundedSync(context, "reading which shapes name a chart's parts");
  for (const slide of slides) {
    const mine = asked.filter((a) => a.slide === slide);
    // Read lazily, so a tag past the slide's budget is never parsed.
    slide.index = buildClaimIndex(
      mine.map((a) => ({
        id: a.id,
        bytes: () => tagValue(a.parts)?.length ?? 0,
        read: () => partIdsOf(a.parts, a.id),
      })),
    );
  }
  return slides;
}

/** What the host says of a shape's name and place; nothing it did not answer for. */
function placedOf(shape: PowerPoint.Shape | undefined): Placed {
  if (!shape || loadedValue(() => shape.isNullObject) === true) return {};
  return {
    name: loadedValue(() => shape.name),
    left: loadedValue(() => shape.left),
    top: loadedValue(() => shape.top),
  };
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

/** The most peers' config tags read on one slide; a peer past it counts as fitting its own scene. */
export const MAX_PEER_CONFIGS = 16;

/** One sync, and only when some chart has an identical-list peer: those peers' config tags, for what each would draw. */
async function readPeerConfigs(
  context: PowerPoint.RequestContext,
  slides: SlideClaims[],
  claims: ReadonlyMap<unknown, ClaimsAgainst>,
): Promise<void> {
  let asked = 0;
  for (const slide of slides) {
    const peers = new Set<string>();
    for (const c of claims.values()) for (const id of c.identical) if (slide.byId.has(id)) peers.add(id);
    for (const id of [...peers].slice(0, MAX_PEER_CONFIGS)) {
      const config = slide.byId.get(id)!.tags.getItemOrNullObject(CHART_TAG);
      config.load("value");
      slide.peerConfigs.set(id, config);
      asked++;
    }
  }
  if (asked) await boundedSync(context, "reading the charts that share a parts list");
}

/** The scene an entry's stored config draws today, or undefined when it has none worth the name. */
function storedScene(config: PowerPoint.Tag | undefined): Scene | undefined {
  const raw = config && configTagValue(config);
  if (!raw) return undefined;
  try {
    return buildStoredScene(JSON.parse(raw) as ChartConfig);
  } catch {
    return undefined;
  }
}

/**
 * Whether a PEER of an identical list sits around its own anchor where its own stored scene puts the listed shapes.
 *
 * Unknown is yes. A peer that was not read, or whose tag the host would not
 * answer for or that is too large to be a config, blocks the claimant: the
 * claimant is asking to delete, and what cannot be seen cannot be ruled out. A
 * peer with no config tag at all is not a chart and cannot have drawn these.
 */
function peerFitsItsOwnScene(slide: SlideClaims, id: string, parts: readonly Placed[]): boolean {
  const tag = slide.peerConfigs.get(id);
  if (!tag) return true;
  const gone = loadedValue(() => tag.isNullObject);
  if (gone === undefined) return true;
  if (gone) return false;
  const raw = configTagValue(tag);
  if (!raw) return true;
  return partsFitScene(storedScene(tag), placedOf(slide.byId.get(id)), parts);
}

/**
 * Whether this chart is the one the shapes of an IDENTICAL list were drawn for.
 *
 * It is, when they sit around its anchor where its own scene puts them AND no
 * other holder of the list sits around ITS anchor where ITS scene puts them. The
 * first half alone is the claimant's own word (it wrote the config the scene
 * comes from), and the second is what it cannot forge: the victim of a copied
 * list fits its own scene. A same-spot paste fits as well as the original, so
 * with nothing to tell the two apart neither is the owner and neither deletes.
 */
function ownsIdenticalList<E extends NamedEntry>(
  e: E,
  peers: string[],
  slide: SlideClaims,
  again: { shape: PowerPoint.Shape; parts: (PowerPoint.Shape | undefined)[] } | undefined,
): boolean {
  const scene = storedScene(e.wasConfig);
  const listed = again?.parts ?? e.parts ?? [];
  const parts = listed.map((p) => (p && (again || isLive(p)) ? placedOf(p) : {}));
  const anchor = placedOf(again ? again.shape : e.old && isLive(e.old) ? e.old : undefined);
  if (!partsFitScene(scene, anchor, parts)) return false;
  return !peers.some((id) => peerFitsItsOwnScene(slide, id, parts));
}

/** Decide one chart against the slide: copy or forgery (its list is dropped), overlap (the shared ids are), or clear. */
function judgeChart<E extends NamedEntry>(
  e: E,
  mine: ReadonlySet<string>,
  slide: SlideClaims,
  claims: ClaimsAgainst | undefined,
  again: { shape: PowerPoint.Shape; parts: (PowerPoint.Shape | undefined)[] } | undefined,
  foreign: Set<E>,
  anchors: Map<E, Set<string>>,
): void {
  const own = e.it.target.shapeId;
  const detail = { slideId: slide.slideId, shapeId: own, of: e.it.target.partIds!.length };
  if (slide.index.exhausted) {
    foreign.add(e);
    trace("update", "a slide's parts tags name more ids than are read — leaving the parts alone", detail);
    return;
  }
  if (!claims || claims.unknown) {
    foreign.add(e);
    trace("update", "a slide's parts tags are too tangled to rule on — leaving the parts alone", detail);
    return;
  }
  if (claims.overlap.size) {
    const dropped = anchors.get(e) ?? new Set<string>();
    for (const n of claims.overlap) dropped.add(n);
    anchors.set(e, dropped);
    trace(
      "update",
      "a chart's parts list overlaps another chart's without being a copy — leaving the shared ids alone",
      { ...detail, alsoNamedBy: claims.firstOther, shared: claims.overlap.size },
    );
  }
  if (claims.identical.length && !ownsIdenticalList(e, claims.identical, slide, again)) {
    foreign.add(e);
    trace("update", "a chart's parts list names shapes another chart on the slide names too — leaving them alone", {
      ...detail,
      alsoNamedBy: claims.identical[0],
      shared: mine.size,
    });
  }
}
