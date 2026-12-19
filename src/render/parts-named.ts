/**
 * Which of an update's ungrouped charts name parts that another shape on the slide names too.
 *
 * Split out of `update-chart.ts`; the index and the evidence it reads are pure
 * and live in `parts-claims.ts`.
 */
import { buildChart } from "../core/chart";
import type { Scene } from "../core/scene";
import { trace } from "../core/trace";
import type { ChartConfig } from "../core/types";
import { CHART_PARTS_TAG, CHART_TAG, configTagValue, isPlaceholderShape, partIdsOf } from "./chart-tags";
import { boundedSync } from "./host-deadline";
import { errorText } from "./office-error-text";
import { isLive, loadedItems, loadedValue, untrack } from "./office-proxy-read";
import { buildClaimIndex, claimsAgainst, type ClaimIndex, type Placed, partsFitScene } from "./parts-claims";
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
 * It owns the list only if no other shape with the list fits it as well. A chart
 * that cannot show it (a host that read no geometry, a config that will not
 * build, a copy pasted exactly over its original) has its list dropped, like the
 * other: a stray under a redraw is a visible, fixable outcome, and a wrong delete
 * of someone else's chart is neither (the rule `confirmedParts` already states).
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
 * more ids than the budget is not read to the end and rules out nothing: its
 * charts keep their parts, redrawing the anchor alone.
 *
 * Best-effort: a slide the host will not list says nothing, and the caller then
 * behaves exactly as it did before this existed.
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
      for (const e of charts) judgeChart(e, idSets.get(e)!, slide, recovered.get(e), foreign, anchors);
      for (const p of slide.read) untrack(p);
    }
  } catch (err) {
    trace("update", "could not ask who else names a chart's parts", { error: errorText(err) });
  }
  return { foreign, anchors };
}

/** One slide, read: every shape's parts tag in an index, the shapes by id, and the config tags of the shapes some list names. */
interface SlideClaims {
  slideId: string;
  index: ClaimIndex;
  byId: Map<string, PowerPoint.Shape>;
  configs: Map<string, PowerPoint.Tag>;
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
    slide.index = buildClaimIndex(mine.map((a) => ({ id: a.id, read: () => partIdsOf(a.parts, a.id) })));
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

/** The scene an entry's stored config draws today, or undefined when it has none worth the name. */
function storedScene(config: PowerPoint.Tag | undefined): Scene | undefined {
  const raw = config && configTagValue(config);
  if (!raw) return undefined;
  try {
    return buildChart(JSON.parse(raw) as ChartConfig);
  } catch {
    return undefined;
  }
}

/**
 * Whether this chart is the one the shapes of an IDENTICAL list were drawn for.
 *
 * It is, when they sit around its anchor where its own scene puts them AND they
 * do not sit just as well around any other shape with the same list. The second
 * half is what a forgery lying exactly over the real chart cannot pass, and what a
 * same-spot paste of a real chart cannot either: with nothing to tell the two
 * apart, neither is the owner and neither deletes.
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
  return !peers.some((id) => partsFitScene(scene, placedOf(slide.byId.get(id)), parts));
}

/** Decide one chart against the slide: copy or forgery (its list is dropped), overlap (the shared ids are), or clear. */
function judgeChart<E extends NamedEntry>(
  e: E,
  mine: ReadonlySet<string>,
  slide: SlideClaims,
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
  const claims = claimsAgainst(own, mine, slide.index);
  if (claims.unknown) {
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
