/**
 * Updating charts, step one: find the charts to update and the old parts each one owns.
 *
 * Reads the slides, settles which listed shapes are provably the chart's own (`settleListedParts`), re-reads the shapes
 * the host refused, and hands back `ResolvedChart`s. Split out of `update-chart.ts`; it writes nothing to the deck.
 */
import { type Scene } from "../core/scene";
import { trace } from "../core/trace";
import { hostAnswered, isLive, loadedValue, queueNullCheck, tagValue } from "./office-proxy-read";
import { errorText } from "./office-error-text";
import type { EditTarget, InsertOptions } from "./render-types";
import { boundedSync } from "./host-deadline";
import { slideIdsListed } from "./slide-listed";
import { CHART_DRAW_TAG, CHART_TAG, isPlaceholderShape } from "./chart-tags";
import { readSceneTags, SCENE_FIRST_BATCH, sceneKeyOf } from "./scene-tags";
import { queueGroupMembers, queuePartReads } from "./group-members";
import { withStandingFrame } from "./begun-frame";
import { withTrueAnchor } from "./frame-origin";
import { drawnByEngine } from "./part-evidence";
import { partsNamedByAnotherChart } from "./parts-named";
import { judgeList } from "./list-fit";
import { ownAnchors } from "./anchor-proof";

/**
 * What a write reads off a chart's anchor, by its id or, when the host refuses that, off the slide's list. The LIVE position: the
 * caller's EditTarget is a snapshot from when the chart was loaded, so measuring a drag against it would put a chart dragged since
 * back. The name and the size: an ungrouped chart's anchor is node 0 of its scene, and a picture's box is the only record of a resize.
 */
const ANCHOR_FIELDS = ["id", "left", "top", "type", "name", "width", "height"];

/** A chart's shapes as the slide's own list gave them, and what its anchor said when it was asked again. */
interface Recovered {
  shape: PowerPoint.Shape;
  parts: (PowerPoint.Shape | undefined)[];
  tags?: AnchorTags;
}

/**
 * Second chance for the shapes a by-id lookup would not resolve. PowerPoint on the web refuses `shapes.getItem(id)` for shapes a run
 * has recently created, yet answers a collection read of the same slide, so this recovers the update itself where the refusal was
 * read as "the user deleted this chart".
 *
 * Returns the shapes keyed by the ENTRY that asked, never by shape id: PowerPoint numbers shapes per slide, so charts on different
 * slides routinely share an id (measured: 423 of 469 archived decks with an inventory hold two `PowerChart` groups under one id), and
 * an id-keyed map gave two charts the same proxy, so one redraw deleted the other chart's group. A shape absent from its slide is
 * absent from the collection too, so it is simply not in the map.
 *
 * An ungrouped chart's PARTS come back with it, from the same collection (their by-id lookups died in the same refused sync);
 * otherwise a delete took the anchor alone and the rest stayed under every redraw.
 *
 * One extra sync per slide however many charts on it were refused, and only when something went unanswered. Best-effort: a failed
 * re-read leaves the map empty and the caller behaves as it did without this step, the only safe way to add a step to a path whose
 * other outcome is deleting someone's chart.
 */
async function reReadRefusedShapes<E extends { it: { target: EditTarget }; old: PowerPoint.Shape }>(
  context: PowerPoint.RequestContext,
  entries: E[],
  wholeResolveRefused = false,
): Promise<Map<E, Recovered>> {
  const out = new Map<E, Recovered>();
  // A refused sync resolved NOTHING, so every chart in the batch is a candidate: from out here there is no telling which lookup
  // poisoned it.
  const refused = entries.filter((e) => (wholeResolveRefused || !hostAnswered(e.old)) && e.it.target.shapeId);
  if (!refused.length) return out;
  const bySlide = new Map<string, E[]>();
  for (const e of refused) {
    const asked = bySlide.get(e.it.target.slideId) ?? [];
    asked.push(e);
    bySlide.set(e.it.target.slideId, asked);
  }
  trace("update", "a by-id lookup went unanswered — re-reading the slide instead", {
    charts: refused.length,
    slides: bySlide.size,
  });
  try {
    const reads = [...bySlide.keys()].map((slideId) => {
      const shapes = context.presentation.slides.getItemOrNullObject(slideId).shapes;
      shapes.load(ANCHOR_FIELDS.map((f) => `items/${f}`).join());
      return { slideId, shapes };
    });
    await boundedSync(context, "re-reading a slide whose shape ids were refused");
    for (const { slideId, shapes } of reads) {
      const items = loadedValue(() => shapes.items);
      if (!items?.length) continue;
      // Matched within THIS slide's own collection: an id means something only beside its slide.
      const byId = new Map<string, PowerPoint.Shape>();
      for (const sh of items) {
        const shId = loadedValue(() => sh.id);
        if (typeof shId === "string" && !byId.has(shId)) byId.set(shId, sh);
      }
      const listed = (id: string) => byId.get(id);
      for (const e of bySlide.get(slideId) ?? []) {
        const shape = listed(e.it.target.shapeId);
        if (shape) out.set(e, { shape, parts: (e.it.target.partIds ?? []).map((id) => listed(id)) });
      }
    }
  } catch (err) {
    trace("update", "the re-read of a refused slide would not answer either", { error: errorText(err) });
    return out;
  }
  await readRecoveredAnchors(context, out);
  trace("update", "re-read recovered shapes a by-id lookup had refused", {
    asked: refused.length,
    recovered: out.size,
    // The parts the same read listed, against the parts the chart claims. A short answer is the host re-keying shapes it listed
    // under other ids (see `deleteShapesById`), which leaves those parts behind.
    partsAsked: refused.reduce((n, e) => n + (e.it.target.partIds?.length ?? 0), 0),
    partsListed: [...out.values()].reduce((n, r) => n + r.parts.filter(Boolean).length, 0),
  });
  return out;
}

/** What `queueAnchorReads` asked of an anchor. */
interface AnchorTags {
  /** The config the chart was drawn from. */
  wasConfig: PowerPoint.Tag | undefined;
  wasDraw: PowerPoint.Tag | undefined;
  wasScene: PowerPoint.Tag | undefined;
}

/**
 * Queue what an update has to know of an anchor besides `ANCHOR_FIELDS`: whether it is a picture, and its tags. One function for
 * the first read and for the one after a refusal: a chart the second read had left half known lost the size the person gave it.
 */
function queueAnchorReads(old: PowerPoint.Shape, nonce: string | undefined, withText: boolean): AnchorTags {
  // An unanswered fill makes the count of `unlistedOldShapes` "unknown"; the stored render flag does not stand in, because it is
  // wrong both ways.
  try {
    old.fill.load("type");
  } catch {
    /* unanswered */
  }
  // Wrapped, because `old` may name a shape the user has deleted, and reading `.tags` off a resolved-to-nothing proxy THROWS at
  // queue time, out of the whole run (measured on a real host: "Cannot read properties of undefined (reading 'add')", four times in
  // one run); the liveness check that would catch it is a sync away. No tags read is simply no fast path.
  try {
    const wasConfig = old.tags.getItemOrNullObject(CHART_TAG);
    wasConfig.load("value");
    // The anchor's draw tag, for `ownAnchors`. A target that REMEMBERS a nonce has the value read (one per target; a long value has
    // no length-first form to ask for, so it is accepted, not capped). A target WITHOUT one (an older build's chart, a settle that
    // could not write one, a scan that refused an over-long value: `nonceField`) is proven by its config tag alone, so only the KEY
    // is asked: a shape that holds a draw tag is not an anchor the nonce-less target was read from.
    const wasDraw = old.tags.getItemOrNullObject(CHART_DRAW_TAG);
    wasDraw.load(nonce ? "value" : "key");
    // The KEY only: its text is asked for later, in batches under a budget (`readSceneTags`).
    return { wasConfig, wasDraw, wasScene: sceneKeyOf(old, withText) };
  } catch {
    return { wasConfig: undefined, wasDraw: undefined, wasScene: undefined };
  }
}

/**
 * What the refused sync was to say of the anchors a re-read recovered, in a sync of its own, so a host that refuses this one too
 * costs these answers only and never the recovery. Not of a placeholder, whose tags refuse the sync (`ownAnchors`).
 */
async function readRecoveredAnchors(
  context: PowerPoint.RequestContext,
  recovered: Map<{ it: { target: EditTarget } }, Recovered>,
): Promise<void> {
  if (!recovered.size) return;
  let texts = 0;
  try {
    for (const [e, r] of recovered)
      if (!isPlaceholderShape(r.shape))
        r.tags = queueAnchorReads(r.shape, e.it.target.nonce, texts++ < SCENE_FIRST_BATCH);
    await boundedSync(context, "reading the recovered anchors");
  } catch (err) {
    trace("update", "the recovered anchors would not answer", { error: errorText(err) });
  }
}

/**
 * The parts of an ungrouped chart that are there to be deleted with it: a part the by-id lookup confirmed (`isLive`), else the one
 * the slide's own collection listed under that id when the lookup was refused (appearing there is positive proof). A part neither
 * confirms is left alone: deleting a shape we cannot see risks taking something that is not ours, while a stray under the redraw is
 * visible and fixable. `listed` is aligned with `parts` (both follow `partIds`), which keeps one part from being deleted twice
 * through two proxies.
 */
export function confirmedParts(
  parts: PowerPoint.Shape[],
  listed: (PowerPoint.Shape | undefined)[],
): PowerPoint.Shape[] {
  const there: PowerPoint.Shape[] = [];
  parts.forEach((p, k) => {
    const shape = isLive(p) ? p : listed[k];
    if (shape) there.push(shape);
  });
  return there;
}

/** The positions in `parts` the host confirmed (what `confirmedParts` deletes), so a caller can name them by id. */
export function confirmedAt(parts: PowerPoint.Shape[], listed: (PowerPoint.Shape | undefined)[]): number[] {
  const at: number[] = [];
  parts.forEach((p, k) => {
    if (isLive(p) || listed[k]) at.push(k);
  });
  return at;
}

/**
 * The chart's listed parts with every one that is readable and NOT demonstrably the chart's own taken out, `parts` and `listed` kept
 * aligned. A part the host has not answered for (null, or not in the re-read) is passed through: it is never deleted or written
 * either (`confirmedParts`, `isLive`), and dropping it would change the one-for-one count the in-place path checks.
 *
 * `leave` is what `partsNamedByAnotherChart` ruled out; `owned` is what it ruled IN (the part's own tag names this chart, so no name
 * test). Every other part has no owner tag and is kept only if it carries an engine-style name.
 */
function ownParts(
  parts: PowerPoint.Shape[],
  listed: (PowerPoint.Shape | undefined)[],
  ids: string[],
  verdict: { leave?: Set<string>; owned?: Set<string> },
): { parts: PowerPoint.Shape[]; listed: (PowerPoint.Shape | undefined)[]; ids: string[] } {
  const keep = parts.map((p, k) => {
    if (verdict.leave?.has(ids[k])) return false;
    const shape = isLive(p) ? p : listed[k];
    if (!shape) return true;
    if (verdict.owned?.has(ids[k])) return true;
    const ok = drawnByEngine(shape);
    if (!ok) trace("update", "a listed part does not carry an engine-style name — leaving it alone", { index: k });
    return ok;
  });
  return {
    parts: parts.filter((_, k) => keep[k]),
    listed: listed.length ? listed.filter((_, k) => keep[k]) : listed,
    ids: ids.filter((_, k) => keep[k]),
  };
}

/** One chart to update, as the caller asked for it. */
export interface UpdateItem {
  scene: Scene;
  target: EditTarget;
  opts?: InsertOptions;
}

/** A chart whose old shape the host confirmed, with everything read about it in the same syncs. */
export interface ResolvedChart {
  it: UpdateItem;
  /** The chart's place in what was asked. See `withPerItemAnswer`. */
  k: number;
  old: PowerPoint.Shape;
  parts: PowerPoint.Shape[];
  /** A grouped chart's members, read in the resolve sync. See `queueGroupMembers`. */
  groupMembers: PowerPoint.ShapeScopedCollection | undefined;
  /** The config and scene-fingerprint tags, read in the same sync. */
  wasConfig: PowerPoint.Tag | undefined;
  /** The anchor's draw nonce tag, read in the same sync: see `ownAnchors`. */
  wasDraw: PowerPoint.Tag | undefined;
  wasScene: PowerPoint.Tag | undefined;
  /** The shape came back from a collection read, which is positive proof it exists. */
  reacquired: boolean;
  /** The parts the slide's own collection listed, when the by-id lookups were refused. */
  listedParts: (PowerPoint.Shape | undefined)[];
  /** The slide ids of `parts`, one each and in the same order: what a delete of them is named by. */
  partIds: string[];
  /**
   * Every id the chart's parts list named when it was asked about, whatever any read of the slide said of it. A short
   * listing drops ids from `partIds` (they read as not on the slide), so what an update kept is judged against these.
   */
  listedIds: string[];
  /** The listed ids that provably belong to ANOTHER chart: never this chart's to delete, and never counted as left behind. */
  another: Set<string>;
  /**
   * The anchor was dragged away from its parts and its own binding says it is the original (`judgeList`): its parts are not where an
   * in-place write would put them, so the chart is redrawn, never written in place.
   */
  partsApart?: true;
  /** Where the chart sits on the slide now. */
  at: { left: number; top: number };
}

/** The ids each of these slides lists, in one sync; a slide the host would not list has no entry. */
async function idsOnSlides(
  context: PowerPoint.RequestContext,
  slides: string[],
  why: string,
): Promise<Map<string, Set<string>>> {
  const present = new Map<string, Set<string>>();
  try {
    const reads = slides.map((slideId) => {
      const shapes = context.presentation.slides.getItemOrNullObject(slideId).shapes;
      shapes.load("items/id");
      return { slideId, shapes };
    });
    await boundedSync(context, why);
    for (const { slideId, shapes } of reads) {
      const items = loadedValue(() => shapes.items);
      if (!items) continue;
      const ids = new Set<string>();
      for (const sh of items) {
        const id = loadedValue(() => sh.id);
        if (typeof id === "string") ids.add(id);
      }
      present.set(slideId, ids);
    }
  } catch (err) {
    trace("update", "could not list a slide to check a parts list against", { error: errorText(err) });
  }
  return present;
}

/**
 * Each chart's parts list cut down to the ids that are on its slide. The list is read from a deck we may not have written, and every
 * id cost a by-id lookup (200,000 ids, 200,000 lookups). A shape not on the slide cannot be deleted or written to, so it is dropped
 * once, before anything is queued, which bounds the cost by what the slide holds. A slide the host will not list gets no parts list:
 * the chart is redrawn alone and its parts left where they are, a visible stray and never a wrong delete.
 */
async function withListsOnTheSlide<T extends { it: UpdateItem }>(
  context: PowerPoint.RequestContext,
  charts: T[],
): Promise<T[]> {
  const slides = [...new Set(charts.filter((c) => c.it.target.partIds?.length).map((c) => c.it.target.slideId))];
  if (!slides.length) return charts;
  const present = await idsOnSlides(context, slides, "listing the shapes a parts list may name");
  // A listing that lacks a listed id MAY BE SHORT (a host can answer a collection read short, once), and a short one reads a part as
  // not on the slide, so it is neither deleted nor said to be left. Asked once more, only for slides where an id is missing; an id
  // the user deleted by hand is still missing the second time.
  const short = slides.filter((slideId) => {
    const there = present.get(slideId);
    return charts.some(
      (c) => c.it.target.slideId === slideId && there && c.it.target.partIds?.some((id) => !there.has(id)),
    );
  });
  if (short.length) {
    const again = await idsOnSlides(context, short, "listing the shapes a parts list names once more");
    for (const [slideId, ids] of again) present.set(slideId, ids);
  }
  // One slide's charts' lists are about its shapes, each named once, so the sum cannot honestly pass what the slide holds; twice that
  // has room for every Ctrl+D copy. A list past it is a tag naming shapes it has no right to: that chart is redrawn alone.
  const spent = new Map<string, number>();
  return charts.map((c) => {
    const listed = c.it.target.partIds;
    if (!listed?.length) return c;
    const there = present.get(c.it.target.slideId);
    let partIds = there ? listed.filter((id) => there.has(id)) : undefined;
    if (there && partIds) {
      const total = (spent.get(c.it.target.slideId) ?? 0) + partIds.length;
      spent.set(c.it.target.slideId, total);
      if (total > there.size * 2) {
        trace(
          "update",
          "the parts lists of a slide's charts name more shapes than it holds — leaving the parts alone",
          {
            slideId: c.it.target.slideId,
            shapeId: c.it.target.shapeId,
            listed: partIds.length,
            onSlide: there.size,
          },
        );
        partIds = undefined;
      }
    }
    return { ...c, it: { ...c.it, target: { ...c.it.target, partIds } } };
  });
}

/**
 * A slide the host answered null for is gone only when the deck's own slide list agrees. Listed there, or the list not read, the
 * chart is unconfirmed: "That chart is no longer on the slide" would be said of a chart the deck lists. Asked only for a null
 * answer (`slideIdsListed`), so a run in which every slide resolves adds no sync.
 */
async function keepListedSlidesUnproven(
  context: PowerPoint.RequestContext,
  found: { it: UpdateItem; slide: PowerPoint.Slide; k: number }[],
  unproven: Set<number>,
): Promise<void> {
  const nulled = found.filter(({ slide }) => loadedValue(() => slide.isNullObject) === true);
  if (!nulled.length) return;
  const listed = await slideIdsListed(
    context,
    nulled.map(({ it }) => it.target.slideId),
  );
  for (const { it, k } of nulled) if (!listed || listed.has(it.target.slideId)) unproven.add(k);
}

/**
 * What each chart's parts list comes to once the other charts and the anchor have been asked: which listed parts are its own to rewrite or
 * delete (`ownParts`), and whether its anchor alone was dragged away from them (`judgeList`).
 */
async function settleListedParts<
  E extends {
    it: UpdateItem;
    k: number;
    old: PowerPoint.Shape;
    parts: PowerPoint.Shape[];
    wasConfig: PowerPoint.Tag | undefined;
    wasDraw: PowerPoint.Tag | undefined;
    wasScene: PowerPoint.Tag | undefined;
  },
>(
  withOld: E[],
  recovered: Map<E, Recovered>,
  v: {
    foreign: Set<E>;
    leave: Map<E, Set<string>>;
    owned: Map<E, Set<string>>;
    another: Map<E, Set<string>>;
  },
  items: UpdateItem[],
) {
  const { foreign, leave, owned, another } = v;
  const settled = [];
  for (const e of withOld) {
    const again = recovered.get(e);
    const base = foreign.has(e) ? { ...e, parts: [] as PowerPoint.Shape[] } : e;
    const listedParts = again && !foreign.has(e) ? again.parts : ([] as (PowerPoint.Shape | undefined)[]);
    // The tag is read from a deck the user may not have written: keep only the listed shapes that show an engine-style name
    // (`part-evidence.ts`). A legacy chart's Ctrl+D copy names the original's shapes: when the listed parts say so, the whole list is
    // another chart's.
    const judged = await judgeList(e, base.parts, listedParts, {
      foreign: foreign.has(e),
      owned: owned.get(e),
      leave: leave.get(e),
      another: another.get(e),
    });
    const { notMine, draggedHome, strangers } = judged;
    // The anchor alone was dragged and its own binding says it is the original: only the parts the scene vouches for are its to delete.
    const apart = draggedHome ? new Set(draggedHome) : undefined;
    const notVouched = apart ? (e.it.target.partIds ?? []).filter((_, k) => !apart.has(k)) : [];
    const leaveE = notMine
      ? new Set(e.it.target.partIds)
      : apart
        ? new Set([...(leave.get(e) ?? []), ...notVouched])
        : strangers
          ? new Set([...(leave.get(e) ?? []), ...strangers])
          : leave.get(e);
    const own = ownParts(base.parts, listedParts, e.it.target.partIds ?? [], { leave: leaveE, owned: owned.get(e) });
    // What the ask named, before any short listing or verdict cut it: the ids an update that kept shapes is judged by.
    const asked = {
      listedIds: items[e.k].target.partIds ?? [],
      another: (notMine ? leaveE : another.get(e)) ?? new Set<string>(),
    };
    const apartFrom = apart ? { partsApart: true as const } : {};
    settled.push(
      again
        ? {
            ...base,
            ...again.tags,
            ...asked,
            ...apartFrom,
            parts: own.parts,
            old: again.shape,
            reacquired: true,
            listedParts: own.listed,
            partIds: own.ids,
          }
        : {
            ...base,
            ...asked,
            ...apartFrom,
            parts: own.parts,
            reacquired: false,
            listedParts: own.listed,
            partIds: own.ids,
          },
    );
  }

  return settled;
}

/**
 * The members of a group that is to become a picture: a size and a title deleted by hand are read off them, and where its
 * frame stands if a write left it part-way (`withStandingFrame`). Asked once its scene mark is known, which only a chart
 * drawn as shapes has: `.group` of a picture is refused.
 */
async function membersOfGroupsToPicture<
  E extends {
    it: UpdateItem;
    old: PowerPoint.Shape;
    parts: PowerPoint.Shape[];
    reacquired: boolean;
    groupMembers?: PowerPoint.ShapeScopedCollection;
    wasScene: PowerPoint.Tag | undefined;
  },
>(context: PowerPoint.RequestContext, charts: E[]): Promise<Map<E, PowerPoint.ShapeScopedCollection>> {
  const members = new Map<E, PowerPoint.ShapeScopedCollection>();
  for (const e of charts) {
    if (!e.it.opts?.pictureBase64 || e.it.target.anchorIsNoGroup || e.groupMembers || e.parts.length || e.reacquired)
      continue;
    const queued = e.wasScene && tagValue(e.wasScene) ? queueGroupMembers(e.old) : undefined;
    if (queued) members.set(e, queued);
  }
  if (!members.size) return members;
  try {
    await boundedSync(context, "reading the shapes of a chart that becomes a picture");
  } catch (err) {
    trace("update", "the shapes of a chart that becomes a picture were not read", { error: errorText(err) });
    return new Map();
  }
  return members;
}

/**
 * Steps 1 of an update: find each chart's slide and old shapes, and keep the
 * ones the host confirms are still there. Empty when none are.
 */
export async function resolveChartsToUpdate(
  context: PowerPoint.RequestContext,
  items: UpdateItem[],
  unproven: Set<number>,
  noConfig: Set<number>,
): Promise<ResolvedChart[]> {
  // 1. Resolve every old shape in one sync. getItemOrNullObject, never getItem: the user may have deleted, undone or closed the slide
  // since we read it, and getItem THROWS on a stale id (`InvalidParam passed to GetItem(id)`, 5010), which is a normal condition. A
  // chart whose slide is gone is nothing to do. `k` is the chart's place in what was asked (see `withPerItemAnswer`), because the
  // filters below drop charts.
  const found = items.map((it, k) => {
    const slide = context.presentation.slides.getItemOrNullObject(it.target.slideId);
    queueNullCheck(slide);
    return { it, slide, k };
  });
  await boundedSync(context, "resolving the charts' slides");

  // Confirmed present, never merely "not confirmed gone": a slide the host would not answer for is not one to delete a chart off.
  const present = found.filter(({ slide }) => isLive(slide));
  // A slide the host would not ANSWER for is not a slide that is gone: the chart is unconfirmed, never reported deleted.
  for (const { slide, k } of found) if (loadedValue(() => slide.isNullObject) === undefined) unproven.add(k);
  await keepListedSlidesUnproven(context, found, unproven);
  if (!present.length) return [];
  const live = await withListsOnTheSlide(context, present);
  let sceneTexts = 0;
  const withOld = live.map(({ it, k }) => {
    // A FRESH handle for the lookups: the one the liveness check resolved is a sync old, and a sync-old by-id handle on a slide
    // added this session is what the web host refuses. The check keeps its own proxy.
    const shapes = context.presentation.slides.getItemOrNullObject(it.target.slideId).shapes;
    const old = shapes.getItemOrNullObject(it.target.shapeId);
    old.load(ANCHOR_FIELDS.join());
    const tags = queueAnchorReads(old, it.target.nonce, sceneTexts++ < SCENE_FIRST_BATCH);
    // An ungrouped chart is more than its tagged shape (see CHART_PARTS_TAG). Resolved in this same sync, so the delete knows which
    // of them the user has since removed by hand.
    const parts = (it.target.partIds ?? []).map((id) => shapes.getItemOrNullObject(id));
    // Each part has to be LOADED, not merely resolved: an unloaded getItemOrNullObject proxy takes no part in the sync, so
    // `isNullObject` is never populated and reading it throws PropertyNotLoaded (what editing any UNGROUPED chart did). See
    // `queueNullCheck`.
    for (const p of parts) queuePartReads(p);
    // A grouped chart has no parts tag by design (its shapes are deleted with the group), so the in-place update refused every grouped
    // chart for want of a list. The group is read directly at PowerPointApi 1.8 (`shape.group.shapes`; the 2022 note in office-js#3014
    // that sub-shapes "cannot be reached" is out of date), queued in the SAME sync as the part lookups and only when there is no parts
    // list.
    //
    // It is not free: `Shape.group` on a shape that is not a group returns GeneralException and POISONS the sync it was queued in
    // (measured: exactly 2 per round over the last twenty rounds, `errorLocation: Shape.group`), which costs a whole extra resolve
    // (`a by-id lookup refused the whole resolve`). It fires on every chart because the parts list is usually absent when this is
    // checked. A chart that arrives carrying parts never queues `.group`, so the parts-list repair may remove the cost; left until
    // measured.
    // Nor does one that is a picture now (Explode knows), or is about to be one: neither is written in place.
    const grouped = !parts.length && !it.target.anchorIsNoGroup && !it.opts?.ofPicture && !it.opts?.pictureBase64;
    const groupMembers = grouped ? queueGroupMembers(old) : undefined;
    return { it, k, old, parts, groupMembers, ...tags };
  });
  // What the batch arrived carrying, taken before the sync that may refuse it. `withParts` counts every chart in the batch.
  // `queuedGroup` is the population that can throw (`.group` on a non-group poisons this sync); it is NOT `charts - withParts`, since
  // `queueGroupMembers` also returns undefined below PowerPointApi 1.8 and when the refusal is latched. No emptiness guard, on
  // purpose: `present.length` returned above, so `withOld` holds at least one chart.
  trace("update", "parts lists at the update", {
    charts: withOld.length,
    withParts: withOld.filter((e) => e.parts.length > 0).length,
    queuedGroup: withOld.filter((e) => e.groupMembers !== undefined).length,
  });
  // The refusal lands HERE, not on the proxies: a by-id lookup the host will not honour poisons the SYNC it was queued in
  // (`InvalidParam passed to GetItem(id)`, errorLocation `ShapeCollection.getItem`), so an unguarded sync took the whole update down,
  // every chart in the batch included, and the caller saw only a null target. It is the common case (measured: 46 of the 47 recorded
  // `explode a degraded picture` failures carry `idRefusals > 0`).
  let refusedResolve = false;
  try {
    await boundedSync(context, "resolving the charts' shapes");
  } catch (err) {
    // Never swallowed: recorded, then recovered from. If the re-read below cannot save it either, `alive` empties and the caller
    // behaves as before.
    refusedResolve = true;
    trace("update", "a by-id lookup refused the whole resolve — re-reading the slides instead", {
      charts: withOld.length,
      error: errorText(err),
    });
  }

  // Ask again before deciding anything is gone. A by-id lookup is what PowerPoint on the web reliably refuses and a collection read
  // is what it reliably honours. Two ways in: the sync refused outright (NOTHING in the batch resolved, so every chart is asked
  // about), or it succeeded and left a proxy unanswered (`hostAnswered`). Costs nothing on a healthy host.
  const recovered = await reReadRefusedShapes(context, withOld, refusedResolve);
  // The recovered chart is MARKED (`reacquired`), not merely swapped: a shape from a collection read is not a null-object proxy, so
  // `isNullObject` never populates and `isLive` answers false, which would walk the chart straight back into the predicate the
  // re-read exists to get past. Appearing in the slide's own collection is positive proof the shape exists. Looked up by the ENTRY,
  // not by shape id, since ids repeat across slides (see `reReadRefusedShapes`).
  // A parts list another chart on the slide names too is not this chart's to
  // write to or delete — see `partsNamedByAnotherChart`. Asked of the ENTRIES
  // before they are re-wrapped below, because the set is keyed by them.
  const { foreign, leave, owned, another } = await partsNamedByAnotherChart(context, withOld);
  const withOldSettled = await settleListedParts(withOld, recovered, { foreign, leave, owned, another }, items);

  // A group refused in this batch cannot be re-asked in this batch: both routes in are closed. A recovered proxy's `.group.shapes`
  // answers and then the SYNC throws (measured in production: `viaCollection: 1` with `got: 0`); a fresh by-id proxy's LOOKUP is what
  // poisons the sync, so asking that way spends the same exception. So the sequence `resolving the charts' shapes` GeneralException,
  // re-read recovered the shape, `not updating in place — redrawing` ("no readable group members") is correct: the shape came back,
  // its group did not. The refusal latch is cleared by `forgetGroupReadRefusal` (host-run.ts). `queueGroupMembers` returns a proxy,
  // truthy once queued, so a count of it taken before the sync says nothing about what the sync returned.

  // A target whose SHAPE is gone is treated like one whose slide is gone: nothing to do, because re-rendering would resurrect a chart
  // the user deleted. Silence alone does not count as a deletion: a shape the host said was gone is dropped, and so is one it would
  // not answer for twice. Positions are read off the proxies BEFORE the delete below detaches them. A shape that answers under the
  // remembered id is not yet the chart: see `ownAnchors`.
  const toProve = withOldSettled.filter(({ old, reacquired }) => reacquired || isLive(old));
  const { mine: survivors, unconfirmed, noSettings } = await ownAnchors(context, toProve);
  // A shape the host never answered for, by id or by the slide's own listing, is not a shape that is gone either.
  for (const e of withOldSettled)
    if (!e.reacquired && loadedValue(() => e.old.isNullObject) === undefined) unproven.add(e.k);
  // Not the chart gone: the host could not be asked, so the chart is left as it is and the caller says so.
  for (const e of unconfirmed) unproven.add(e.k);
  // Not the chart gone either: the shape is there and holds no settings, so the chart is not found, and the caller says that.
  for (const e of noSettings) noConfig.add(e.k);
  await readSceneTags(survivors, () => boundedSync(context, "reading the charts' scene fingerprints"));
  const begunGroups = await membersOfGroupsToPicture(context, survivors);
  const alive = survivors.map((e) => {
    // The live position, falling back to the caller's snapshot when the host answered for the shape but not for where it is: the
    // snapshot is stale for a dragged chart (it costs that chart its drag delta), but losing the whole redraw over an unread number is
    // the worse trade.
    const left = loadedValue(() => e.old.left) ?? e.it.target.left;
    const top = loadedValue(() => e.old.top) ?? e.it.target.top;
    // The one place the stored anchor is believed or mended, so every reader of `it.target.origin` below sees the same one (see
    // `withTrueAnchor`, and `withStandingFrame` for a chart a write left part-way).
    const at = { left, top };
    const chart = { ...e, groupMembers: e.groupMembers ?? begunGroups.get(e) };
    return { ...chart, it: withStandingFrame(withTrueAnchor(e.it, e.old, e.wasConfig, e.wasScene, at), chart, at), at };
  });
  return alive;
}
