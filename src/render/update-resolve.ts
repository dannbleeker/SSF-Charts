/**
 * Updating charts, step one: find the charts to update and the old parts each one owns.
 *
 * Reads the slides, settles which listed shapes are provably the chart's own (`settleListedParts`), re-reads the shapes
 * the host refused, and hands back `ResolvedChart`s. Split out of `update-chart.ts`; it writes nothing to the deck.
 */
import { type Scene } from "../core/scene";
import { trace } from "../core/trace";
import { hostAnswered, isLive, loadedValue, queueNullCheck } from "./office-proxy-read";
import { errorText } from "./office-error-text";
import type { EditTarget, InsertOptions } from "./render-types";
import { boundedSync } from "./host-deadline";
import { slideIdsListed } from "./slide-listed";
import { CHART_DRAW_TAG, CHART_TAG } from "./chart-tags";
import { readSceneTags, SCENE_FIRST_BATCH, sceneKeyOf } from "./scene-tags";
import { queueGroupMembers, queuePartReads } from "./group-members";
import { withTrueAnchor } from "./frame-origin";
import { drawnByEngine } from "./part-evidence";
import { partsNamedByAnotherChart } from "./parts-named";
import { judgeList } from "./list-fit";
import { ownAnchors } from "./anchor-proof";

/**
 * Second chance for the shapes a by-id lookup would not resolve.
 *
 * PowerPoint on the web refuses `shapes.getItem(id)` for shapes a run has
 * recently created, and answers a collection read of the same slide perfectly
 * well. Every other user of that asymmetry in this file recovered a TAG with it;
 * this recovers the update itself, which is the one place the refusal was still
 * being read as "the user deleted this chart".
 *
 * Returns the shapes it could re-acquire, keyed by the ENTRY that asked — never
 * by shape id. PowerPoint numbers shapes per slide, so two charts on different
 * slides routinely share an id (423 of the 469 archived decks that carry an
 * inventory hold two `PowerChart` groups under one id), and a map keyed on the
 * id let the later slide's shape overwrite the earlier one's: both charts then
 * held the SAME proxy, one redraw deleted the other chart's group and left its
 * own old one under the new, and drew at the other slide's position. A shape
 * genuinely absent from its slide is absent from the collection too, so it is
 * simply not in the map, and the caller drops it exactly as before.
 *
 * An ungrouped chart's PARTS come back with it. The collection that confirms
 * the tagged shape lists every part of the chart too, and the by-id lookups
 * that would have confirmed them died in the same refused sync — so without
 * this the delete took the anchor alone and the rest of the chart stayed under
 * every redraw, untracked, because the new parts tag names only the new shapes.
 *
 * ONE EXTRA SYNC, and only when something went unanswered. Slides are read
 * once each however many charts on them were refused, because the refusals
 * arrive in batches — a whole update against a freshly added slide is the
 * shape of it — and a read per chart would turn one bad slide into a dozen
 * round trips.
 *
 * Best-effort throughout. A re-read that fails leaves the map empty and the
 * caller behaving precisely as it did before this existed, which is the only
 * safe way to add a step to a path whose other outcome is deleting someone's
 * chart.
 */
async function reReadRefusedShapes<E extends { it: { target: EditTarget }; old: PowerPoint.Shape }>(
  context: PowerPoint.RequestContext,
  entries: E[],
  wholeResolveRefused = false,
): Promise<Map<E, { shape: PowerPoint.Shape; parts: (PowerPoint.Shape | undefined)[] }>> {
  const out = new Map<E, { shape: PowerPoint.Shape; parts: (PowerPoint.Shape | undefined)[] }>();
  // A refused sync resolved NOTHING, so every chart in the batch is a candidate
  // — there is no way to tell from out here which lookup poisoned it, and the
  // others' proxies are just as unloaded.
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
      // `left,top` alongside the id, because the caller reads the live position
      // off whatever proxy it ends up with — and a recovered shape that cannot
      // say where it is costs that chart its drag delta for no reason.
      shapes.load("items/id,items/type,items/name,items/left,items/top");
      return { slideId, shapes };
    });
    await boundedSync(context, "re-reading a slide whose shape ids were refused");
    for (const { slideId, shapes } of reads) {
      const items = loadedValue(() => shapes.items);
      if (!items?.length) continue;
      // Matched within THIS slide's own collection: an id means something only
      // beside the slide it was read from.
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
  await loadRecoveredFills(
    context,
    [...out.values()].map((r) => r.shape),
  );
  trace("update", "re-read recovered shapes a by-id lookup had refused", {
    asked: refused.length,
    recovered: out.size,
    // The parts of ungrouped charts the same read listed, against the parts the
    // chart claims. A short answer here is the host re-keying shapes it listed
    // under other ids (see `deleteShapesById`) and leaves those parts behind.
    partsAsked: refused.reduce((n, e) => n + (e.it.target.partIds?.length ?? 0), 0),
    partsListed: [...out.values()].reduce((n, r) => n + r.parts.filter(Boolean).length, 0),
  });
  return out;
}

/**
 * The fill type of the anchors a re-read recovered, in a sync of its own. A recovered anchor's fill was never read, and "the
 * old chart's other shapes could not be counted" was said over a picture, which has none (the stored `render` flag cannot
 * say it: see `unlistedOldShapes`). Apart from the re-read so that a host that refuses a fill read costs this answer only,
 * never the recovery itself; a refusal leaves the fill unread, which is what it was.
 */
async function loadRecoveredFills(context: PowerPoint.RequestContext, shapes: PowerPoint.Shape[]): Promise<void> {
  if (!shapes.length) return;
  try {
    for (const sh of shapes) sh.fill.load("type");
    await boundedSync(context, "reading the fill of recovered anchors");
  } catch (err) {
    trace("update", "the recovered anchors' fill would not answer", { error: errorText(err) });
  }
}

/**
 * The parts of an ungrouped chart that are there to be deleted with it.
 *
 * A part the by-id lookup confirmed (`isLive`), else the one the slide's own
 * collection listed under that id when the lookup was refused — appearing in the
 * slide's collection is positive proof the shape exists, the same proof that
 * re-acquires the tagged shape. A part neither source confirms is left alone:
 * deleting a shape we cannot see risks taking something that is not ours, while
 * a stray under the redraw is a visible, fixable outcome and a wrong delete is
 * neither.
 *
 * `listed` is aligned with `parts` (both follow the chart's `partIds`), which is
 * what keeps one part from being deleted twice through two proxies.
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
 * The chart's listed parts with every one that is readable and NOT demonstrably
 * the chart's own taken out, `parts` and `listed` kept aligned. A part the host
 * has not answered for (null, or not in the re-read) is passed through: it is
 * never deleted or written either (`confirmedParts`, `isLive`), and dropping it
 * would only change the one-for-one count the in-place path checks.
 *
 * `leave` is what `partsNamedByAnotherChart` ruled out (another chart's anchor,
 * a part someone else drew, a part nobody can vouch for). `owned` is what it ruled
 * IN: the part's own tag names this chart, which needs no name test. Every other
 * part has no owner tag and is kept only if it carries an engine-style name.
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
 * Each chart's parts list cut down to the ids that are on its slide.
 *
 * The list is read out of a deck we may not have written, and every id in it
 * used to cost the host a by-id lookup (200,000 ids, 200,000 lookups) and every
 * neighbour a comparison. A shape that is not on the slide cannot be deleted or
 * written to, so it is dropped here, once, before anything is queued for it, and
 * the cost of an update is bounded by what the slide holds, not by what a tag
 * says. A slide the host will not list gets no parts list at all: the chart is
 * then redrawn alone and its parts are left where they are, which is a visible,
 * fixable stray and never a wrong delete.
 */
async function withListsOnTheSlide<T extends { it: UpdateItem }>(
  context: PowerPoint.RequestContext,
  charts: T[],
): Promise<T[]> {
  const slides = [...new Set(charts.filter((c) => c.it.target.partIds?.length).map((c) => c.it.target.slideId))];
  if (!slides.length) return charts;
  const present = await idsOnSlides(context, slides, "listing the shapes a parts list may name");
  // A LISTING THAT LACKS A LISTED ID MAY BE SHORT, and a short one cuts a part out of the list: it reads as not on the
  // slide, so it is neither deleted nor said to be left (a host that answers a collection read short, once). Asked once
  // more, only for the slides where an id is missing, so a slide whose parts are all there costs nothing; an id the
  // user deleted by hand is still missing the second time and is dropped as before.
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
  // The lists of one slide's charts are about its shapes, each named once: the
  // sum cannot honestly pass what the slide holds, and twice that has room for
  // every Ctrl+D copy. A list past it is a tag naming shapes it has no right to,
  // so that chart is redrawn alone and its parts left where they are.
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
  },
>(
  withOld: E[],
  recovered: Map<E, { shape: PowerPoint.Shape; parts: (PowerPoint.Shape | undefined)[] }>,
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
    // The tag is read from a deck the user may not have written: keep only the
    // listed shapes that show they carry an engine-style name. See `part-evidence.ts`.
    // A legacy chart's Ctrl+D copy names the original's shapes: when the listed parts say so, the whole list is another chart's.
    const judged = await judgeList(e, base.parts, listedParts, {
      foreign: foreign.has(e),
      owned: owned.get(e),
      leave: leave.get(e),
      another: another.get(e),
    });
    const { notMine, draggedHome } = judged;
    // The anchor alone was dragged and its own binding says it is the original: only the parts the scene vouches for are its to delete.
    const apart = draggedHome ? new Set(draggedHome) : undefined;
    const notVouched = apart ? (e.it.target.partIds ?? []).filter((_, k) => !apart.has(k)) : [];
    const leaveE = notMine
      ? new Set(e.it.target.partIds)
      : apart
        ? new Set([...(leave.get(e) ?? []), ...notVouched])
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
 * Steps 1 of an update: find each chart's slide and old shapes, and keep the
 * ones the host confirms are still there. Empty when none are.
 */
export async function resolveChartsToUpdate(
  context: PowerPoint.RequestContext,
  items: UpdateItem[],
  unproven: Set<number>,
  noConfig: Set<number>,
): Promise<ResolvedChart[]> {
  // 1. Resolve every old shape — one sync for all of them.
  //
  // getItemOrNullObject, never getItem: a target names a slide that the user
  // may have deleted, undone, or closed since we read it, and getItem THROWS
  // on a stale id — "InvalidParam passed to GetItem(id)", code 5010, which is
  // a normal condition wearing a crash's clothes. A chart whose slide is gone
  // is not an error, it is nothing to do.
  // `k` is the chart's place in what was asked. The filters below drop charts,
  // and once they have nothing else says which ones — see `withPerItemAnswer`.
  const found = items.map((it, k) => {
    const slide = context.presentation.slides.getItemOrNullObject(it.target.slideId);
    queueNullCheck(slide);
    return { it, slide, k };
  });
  await boundedSync(context, "resolving the charts' slides");

  // Confirmed present, never merely "not confirmed gone". A slide the host
  // would not answer for is one we cannot safely delete a chart off.
  const present = found.filter(({ slide }) => isLive(slide));
  // A slide the host would not ANSWER for is not a slide that is gone: the chart is unconfirmed, never reported deleted.
  for (const { slide, k } of found) if (loadedValue(() => slide.isNullObject) === undefined) unproven.add(k);
  await keepListedSlidesUnproven(context, found, unproven);
  if (!present.length) return [];
  const live = await withListsOnTheSlide(context, present);
  let sceneTexts = 0;
  const withOld = live.map(({ it, k }) => {
    // A FRESH handle for the lookups, not the one the liveness check above
    // just resolved — that one is a sync old by now, and a sync-old by-id
    // handle on a slide added this session is what the web host refuses. The
    // check keeps using its own proxy, because deciding whether the slide is
    // there is exactly what it was resolved for.
    const shapes = context.presentation.slides.getItemOrNullObject(it.target.slideId).shapes;
    const old = shapes.getItemOrNullObject(it.target.shapeId);
    // The shape's LIVE position, queued in the sync this resolution already
    // costs. The caller's EditTarget is a snapshot — the task pane holds one
    // from whenever the chart was loaded — so measuring the user's drag against
    // it reports no movement for a chart that has since been dragged, and the
    // update puts it back where it was. Only the host knows where the shape is
    // now.
    // `type` rides along with the position, on a load this sync already
    // carries. It is the discriminator the orphan instrument could not
    // otherwise get: stranding is only possible for an UNGROUPED chart,
    // because a group is deleted whole — and `partIds` cannot tell the two
    // apart, since a grouped chart has none either. Without this the reading
    // says "no growth" over a population that may have contained nothing at
    // risk, which is not an all-clear and would be read as one.
    //
    // `name,width,height` ride the same load: an ungrouped chart's tagged shape
    // IS node 0, and `tryInPlaceUpdate` checks it against the scene before it
    // writes anything. See `checkShapesAgainstScene`.
    old.load("id,left,top,type,name,width,height");
    // Whether the anchor is a picture fill (one shape) or not, asked in this same sync: see `unlistedOldShapes`.
    // A host without a fill proxy does not answer, and an unanswered fill makes the count "unknown": the stored render flag
    // does not stand in (it is wrong both ways).
    try {
      old.fill.load("type");
    } catch {
      /* unanswered */
    }
    // The config this chart was drawn from, and the fingerprint of the scene
    // it produced — both read in the sync that was already resolving the
    // shape, so the fast path below costs no extra round trip when it does
    // not apply. See `tryInPlaceUpdate`.
    //
    // Wrapped, because `old` may name a shape the user has since deleted and
    // reading `.tags` off a resolved-to-nothing proxy THROWS at queue time —
    // synchronously, out of the whole PowerPoint.run. That is not a theory:
    // the same access is what produced "Cannot read properties of undefined
    // (reading 'add')" on a real host, four times in one run. The liveness
    // check that would have caught it is a sync away, and this has to be
    // queued before it. No tags read is simply no fast path.
    let wasConfig: PowerPoint.Tag | undefined;
    let wasDraw: PowerPoint.Tag | undefined;
    let wasScene: PowerPoint.Tag | undefined;
    try {
      wasConfig = old.tags.getItemOrNullObject(CHART_TAG);
      wasConfig.load("value");
      // The anchor's draw tag, for `ownAnchors`. A target that REMEMBERS a nonce has the nonce read: one value per target,
      // bounded by the target count; a shape that took its id may hold a long value, and a tag value has no length-first
      // form to ask for, so that read is accepted rather than capped. A target WITHOUT one (an older build's chart, a
      // settle that could not write one, a scan that refused an over-long value: `nonceField`) is proven by its config tag
      // alone, which a chart that took its id also carries. Every chart this build draws holds a draw tag, so the KEY is
      // asked, never the value (nothing is transferred, and a long value is not re-read on every update): a shape that
      // holds one is not an anchor the nonce-less target was read from.
      wasDraw = old.tags.getItemOrNullObject(CHART_DRAW_TAG);
      wasDraw.load(it.target.nonce ? "value" : "key");
      // The KEY only: its text is asked for later, in batches under a budget (`readSceneTags`).
      wasScene = sceneKeyOf(old, sceneTexts++ < SCENE_FIRST_BATCH);
    } catch {
      wasConfig = undefined;
      wasDraw = undefined;
      wasScene = undefined;
    }
    // An ungrouped chart is more than its tagged shape (see CHART_PARTS_TAG).
    // Resolved in this same sync, so the delete below already knows which of
    // them the user has since removed by hand.
    const parts = (it.target.partIds ?? []).map((id) => shapes.getItemOrNullObject(id));
    // Each part has to be LOADED, not merely resolved. A getItemOrNullObject
    // proxy nobody loads takes no part in the sync, so `isNullObject` is never
    // populated and reading it throws PropertyNotLoaded — which is what
    // editing any UNGROUPED chart did, and PowerPoint on the web ungroups
    // every chart it cannot group. `old` above only escaped it by accident:
    // its load("left,top") is what put it in the sync — a REAL property,
    // which is the only kind that counts. See `queueNullCheck`.
    for (const p of parts) queuePartReads(p);
    // A GROUPED CHART HAS NO PARTS TAG BY DESIGN — its shapes live inside the
    // group and are deleted with it, so `ungroupedFallback` correctly writes
    // nothing for it. The in-place update then refused every grouped chart for
    // want of a list, which on this host is nearly all of them: 18 of 21 in
    // round 142, and the feature had never once run in 117 rounds.
    //
    // The group can be read directly at PowerPointApi 1.8 — `shape.group.shapes`
    // — which this project already requires for the rasteriser. office-js#3014
    // says sub-shapes "cannot be reached", and that note is from 2022 and is
    // now out of date; the type definitions carry `ShapeGroup.shapes` as a
    // `ShapeScopedCollection`.
    //
    // Queued in the SAME sync as the part lookups above, and only when there
    // is no parts list to use.
    //
    // **"SO IT COSTS NO EXTRA ROUND TRIP" IS WHAT THIS SAID, AND THE ARCHIVE
    // REFUTES IT.** `Shape.group` on a shape that is not a group returns
    // GeneralException — Microsoft's own reference says so — and that POISONS
    // THE SYNC it was queued in. The archive carries it 76 times across 38
    // rounds, and in the last twenty rounds it is EXACTLY 2 EVERY ROUND,
    // deterministic, always `errorLocation: Shape.group`,
    // `statement: var group = itemOrNullObject1.group;`. The very next trace
    // line is `a by-id lookup refused the whole resolve — re-reading the
    // slides instead`. So it costs a whole extra resolve, twice a round.
    //
    // WHY IT FIRES ON EVERY CHART: this is guarded by `parts.length`, and in
    // practice the parts list is not there when it is checked — `withParts`
    // is 0 across 872 charts. Every chart therefore reaches `.group`, and the
    // ones that are not groups throw.
    //
    // "HAS NEVER ONCE BEEN PRODUCED ON THIS HOST" STOOD HERE AND IS NOT WHAT
    // THAT ZERO SHOWS, corrected 2026-09-07. `withParts` is counted only on
    // charts whose in-place update was refused, and 77% of those refusals
    // are refused BECAUSE there is no parts list; the production-side
    // `gotPartsList` is 35. The behaviour this comment describes is
    // unaffected — the guard does fire on every chart — but the reason is
    // "the list is absent here", not "the list is never written".
    //
    // Which means the parts-list repair may remove this by itself: a chart
    // that arrives carrying parts never queues `.group` at all. Left to a
    // round to measure rather than restructured on that theory — the batch
    // shape here has three shipped-broken fixes on record behind it.
    const groupMembers = parts.length ? undefined : queueGroupMembers(old);
    return { it, k, old, parts, groupMembers, wasConfig, wasDraw, wasScene };
  });
  // WHAT THE BATCH ARRIVED CARRYING — the measurement the comment above asks
  // for, taken before the sync that may refuse it.
  //
  // The other `withParts` counter (`churn`, in the redraw loop) cannot answer
  // this: it is incremented only for charts whose in-place update was ALREADY
  // refused, so it counts a pool that excludes its own successes. Reading its
  // 0 as "no chart ever arrives with a parts list" is the inference that was
  // corrected on 2026-09-07. This one counts every chart in the batch,
  // whatever happens to it afterwards.
  //
  // `queuedGroup` is the population that can throw — `.group` on a shape that
  // is not a group returns GeneralException and poisons this sync. It is NOT
  // `charts - withParts`: `queueGroupMembers` also returns undefined when the
  // host is below PowerPointApi 1.8 and when the refusal is already latched
  // for this batch. Those two make it a real reading rather than a restated
  // subtraction, and the number to watch is whether it ever reaches 0.
  //
  // NO EMPTINESS GUARD, deliberately, and this line is why nobody should add
  // one. `tracePartsOutcome` needs its guard because it can be reached with
  // an empty list; this cannot. `items.length` returns at the top of the
  // function and `live.length` returns twenty lines above, so `withOld` holds
  // at least one chart by the time control gets here. A guard here would be a
  // condition no input can make false — an instrument that cannot report
  // nothing, dressed as one that checks.
  trace("update", "parts lists at the update", {
    charts: withOld.length,
    withParts: withOld.filter((e) => e.parts.length > 0).length,
    queuedGroup: withOld.filter((e) => e.groupMembers !== undefined).length,
  });
  // THE REFUSAL LANDS HERE, not on the proxies. A by-id lookup that this host
  // will not honour poisons the SYNC it was queued in — `InvalidParam passed
  // to GetItem(id)`, errorLocation `ShapeCollection.getItem` — so an
  // unguarded sync took the whole update down with it, every chart in the
  // batch included, and the caller saw only a null target.
  //
  // That is the common case rather than the exotic one: 46 of the 47 recorded
  // `explode a degraded picture` failures carry `idRefusals > 0`, and the ones
  // that could report a verdict said the chart was STILL ON THE SLIDE. An
  // update that dies wholesale over a lookup is a silent no-op on a chart the
  // user is looking at.
  let refusedResolve = false;
  try {
    await boundedSync(context, "resolving the charts' shapes");
  } catch (err) {
    // Never swallowed — recorded, then recovered from. If the re-read below
    // cannot save it either, `alive` empties and the caller behaves exactly
    // as it did before this catch existed.
    refusedResolve = true;
    trace("update", "a by-id lookup refused the whole resolve — re-reading the slides instead", {
      charts: withOld.length,
      error: errorText(err),
    });
  }

  // ASK AGAIN, before deciding anything is gone. A by-id lookup is the one
  // thing PowerPoint on the web reliably refuses, and a collection read is the
  // one thing it reliably honours — the same asymmetry the settle pass is
  // built on, and the same one `faults.refuseShapeById` was written to model.
  //
  // Two ways in. The sync refused outright, in which case NOTHING in the batch
  // resolved and every chart needs asking about; or it succeeded and left a
  // proxy unanswered, which `hostAnswered` catches. Both used to end as "the
  // user must have deleted it".
  //
  // Costs nothing on a healthy host: no refusal, nothing unanswered, no read.
  const recovered = await reReadRefusedShapes(context, withOld, refusedResolve);
  // MARKED, not merely swapped. A shape that came back from a collection read
  // is not a null-object proxy at all, so `isNullObject` never populates on it
  // and `isLive` — which reads exactly that — answers false. Substituting the
  // handle without carrying this flag walks the recovered chart straight back
  // into the predicate the re-read exists to get past, and the update goes on
  // failing with the shape sitting in its hand. It did, on the first run of
  // the test below: `recovered: 1 of 1` and a null target in the same trace.
  //
  // The flag is honest rather than a workaround: appearing in its slide's own
  // shape collection is POSITIVE proof the shape exists, and a stronger one
  // than a null-object check, which only ever reports what a by-id lookup
  // thought.
  //
  // Looked up by the ENTRY, not by its shape id: ids repeat across slides, and
  // an id-keyed lookup handed a chart that was never refused — or was refused
  // on its own slide — the proxy of whichever other slide's chart shared its
  // number. See `reReadRefusedShapes`.
  // A parts list another chart on the slide names too is not this chart's to
  // write to or delete — see `partsNamedByAnotherChart`. Asked of the ENTRIES
  // before they are re-wrapped below, because the set is keyed by them.
  const { foreign, leave, owned, another } = await partsNamedByAnotherChart(context, withOld);
  const withOldSettled = await settleListedParts(withOld, recovered, { foreign, leave, owned, another }, items);

  // A GROUP REFUSED IN THIS BATCH CANNOT BE RE-ASKED IN THIS BATCH. It is
  // recovered by the NEXT one, and `forgetGroupReadRefusal()` at the top of
  // the update (`update-chart.ts`) is what does it.
  //
  // Three rounds went into a retry here and it never once produced an in-place
  // update. Both routes into the group are closed, for different reasons, and
  // between them there is no third:
  //
  //     the recovered proxy   the `.group.shapes` property answers, and then
  //                           the SYNC throws — round 267, `viaCollection: 1`
  //                           with `got: 0`, in production
  //     a fresh by-id proxy   the LOOKUP is what poisons the sync it joins, so
  //                           asking this way spends the same exception that
  //                           sent us here. The refusal above was a by-id
  //                           refusal; `faults.refuseShapeById` models exactly
  //                           this and the retry read `got: 0` under it too
  //
  // So the archive's sequence stands, and the fourth line is CORRECT rather
  // than wasteful:
  //
  //     resolving the charts' shapes            GeneralException
  //     a by-id lookup refused the whole resolve — re-reading the slides
  //     re-read recovered shapes                asked 1, recovered 1
  //     not updating in place — redrawing       "no readable group members"
  //
  // The shape really did come back; its GROUP did not, and nothing available
  // inside this context can fetch it. The redraw is the right answer.
  //
  // WHAT MADE THE RETRY LOOK ALIVE FOR THREE ROUNDS, because the mistake is
  // easier to repeat than to spot: `got` counted the queued proxies with
  // `filter(Boolean)`, and `queueGroupMembers` returns a PROXY — truthy the
  // instant it is queued, whether or not the host will honour it. The trace
  // read "got", the test asserted `got > 0` under the message "the retry asked
  // nothing", and both were satisfied by the act of asking. A count taken
  // before the sync cannot report what the sync returned.

  // A target whose SHAPE is gone gets the same treatment as one whose slide
  // is gone: nothing to do. Re-rendering it would resurrect a chart the user
  // deleted — an in-place update that inserts is not an update.
  //
  // STILL TRUE, and the re-read above does not weaken it: a shape the host
  // said was gone is still dropped here, and one it would not answer for
  // twice is dropped too. What changed is that silence alone no longer counts
  // as a deletion.
  // Read the live positions off the proxies BEFORE the delete below detaches
  // them; from here on `at` is where each chart actually sits on the slide.
  // And a shape that answers under the remembered id is not yet the chart: see `ownAnchors`.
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
  const alive = survivors.map((e) => {
    // The live position, falling back to the caller's snapshot when the
    // host answered for the shape but not for where it is. The snapshot is
    // stale for a chart the user has since dragged, which costs that chart
    // its drag delta — a chart drawn back at its recorded origin, not a
    // failed update. Losing the whole redraw over an unread number is the
    // worse trade.
    const left = loadedValue(() => e.old.left) ?? e.it.target.left;
    const top = loadedValue(() => e.old.top) ?? e.it.target.top;
    // THE ONE PLACE the stored anchor is believed or mended, so every reader of
    // `it.target.origin` below (the redraw's frame, the in-place corner check,
    // the target handed back) sees the same one. See `withTrueAnchor`.
    return { ...e, it: withTrueAnchor(e.it, e.old, e.wasConfig, e.wasScene), at: { left, top } };
  });
  return alive;
}
