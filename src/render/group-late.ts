/**
 * Group a chart AFTER its tags, in a context of its own, when the drawing context would not list its shapes.
 *
 * WHY. Real PowerPoint for the web, 2026-12-23: a chart redrawn right after its old one was deleted lists as EMPTY in the context
 * that deleted it for several seconds (four tries over 5.6 s), so `groupAndTagAll` gives grouping up ("no member handle this host
 * will accept") and leaves the chart loose, its config on the anchor and its other shapes on a parts list. The same slide, asked
 * 2 s later after the tags had landed, listed all 40 of the chart's shapes ("after its tags, the loose chart's slide lists").
 * So there is one more thing to try, once, and it costs a handful of syncs only where today's answer is a loose chart.
 *
 * WHAT IT DOES, in a NEW `PowerPoint.run`:
 *   1. lists the slide: every shape the chart drew must be on it, or nothing more is done;
 *   2. proves each shape is this draw's, BY ID AND DRAW NONCE and never by name: the anchor holds the nonce the config sync wrote
 *      (`CHART_DRAW_TAG`) and every part holds the owner `<anchorId>:<nonce>` (`CHART_OWNER_TAG`). A shape without that proof is
 *      not grouped, and a chart with one such shape is not grouped at all (a group a part short is the worst of both);
 *   3. groups them by ids resolved off a fresh slide handle in the grouping sync, as `groupChartShapes` does;
 *   4. writes the tags on the GROUP through `writeChartTags` (the writer the ordinary path uses), so the group is the anchor exactly
 *      as for any grouped chart: config, draw nonce, scene, origin, and no parts list;
 *   5. only once the group's config is confirmed, takes the old tags off the anchor and the parts (best effort: a tag left behind
 *      inside the group is stale, not wrong). If the group's config did not land, the group is taken apart again and the chart is
 *      what it was.
 *
 * Every failure is today's answer: the chart stays loose and the notes say so. It never throws.
 */
import { trace } from "../core/trace";
import { ppRun } from "./host-run";
import { boundedSync, isTimeout } from "./host-deadline";
import { loadedValue } from "./office-proxy-read";
import { errorText } from "./office-error-text";
import { supports } from "./host-support";
import {
  CHART_DRAW_TAG,
  CHART_ORIGIN_TAG,
  CHART_OWNER_TAG,
  CHART_PARTS_TAG,
  CHART_SCENE_TAG,
  CHART_TAG,
  GROUP_NAME,
} from "./chart-tags";
import { OWNER_WRITES_PER_SYNC, ownerValue } from "./owner-tags";
import { applyAltText } from "./shape-draw";
import { type InsertOptions, type SlideThunk, type TargetRef, targetRef } from "./render-types";

/** One loose chart the late stage may group. */
export interface LateChart {
  /** The chart's index in the run's items, to hand the answer back by. */
  index: number;
  slideId: string;
  /** The tagged shape. Also the first of `ids`. */
  anchorId: string;
  /** The nonce the anchor holds (`CHART_DRAW_TAG`): what tells this draw's anchor from another chart that took its id. */
  nonce: string;
  /** Every shape the chart drew, the anchor first. */
  ids: string[];
  opts: InsertOptions;
}

/** What the tag writer says of the group it was handed: the ordinary writer, passed in so this module does not import its caller. */
export type WriteGroupTags = (
  context: PowerPoint.RequestContext,
  group: PowerPoint.Shape,
  chart: LateChart,
  getSlide: SlideThunk,
) => Promise<{ tagged: boolean; nonce?: string }>;

/** What the late stage made of one chart. */
export interface LateGrouped {
  target: TargetRef;
  /** The nonce the group now holds. */
  nonce?: string;
}

/** The most charts one run groups late: each costs about six syncs, and a deck-wide run is not the case this is for. */
const MAX_LATE_CHARTS = 8;

/** The tags the ordinary writer puts on a loose anchor, which a group does not carry on its members. */
const ANCHOR_TAGS = [CHART_TAG, CHART_PARTS_TAG, CHART_DRAW_TAG, CHART_ORIGIN_TAG, CHART_SCENE_TAG];

/** Whether every shape of the chart is on the slide as this context lists it. */
async function slideListsAll(context: PowerPoint.RequestContext, chart: LateChart, getSlide: SlideThunk) {
  const shapes = getSlide().shapes;
  shapes.load("items/id");
  await boundedSync(context, "listing the slide to group the chart late");
  const listed = new Set((shapes.items ?? []).map((s) => loadedValue(() => s.id)).filter(Boolean));
  const missing = chart.ids.filter((id) => !listed.has(id)).length;
  if (missing)
    trace("group", "late grouping: the slide does not list every shape of the chart", {
      index: chart.index,
      listed: listed.size,
      missing,
    });
  return missing === 0;
}

/** Whether every shape carries this draw's proof: the anchor the nonce, each part the owner naming the anchor and the nonce. */
async function everyShapeIsProvenOurs(context: PowerPoint.RequestContext, chart: LateChart, getSlide: SlideThunk) {
  const want = ownerValue(chart.anchorId, chart.nonce);
  let unproven = 0;
  for (let from = 0; from < chart.ids.length; from += OWNER_WRITES_PER_SYNC) {
    const asked = chart.ids.slice(from, from + OWNER_WRITES_PER_SYNC).map((id) => {
      const isAnchor = id === chart.anchorId;
      const tag = getSlide()
        .shapes.getItemOrNullObject(id)
        .tags.getItemOrNullObject(isAnchor ? CHART_DRAW_TAG : CHART_OWNER_TAG);
      tag.load("value");
      return { tag, expected: isAnchor ? chart.nonce : want };
    });
    await boundedSync(context, "proving the chart's shapes are this draw's before grouping them late");
    for (const { tag, expected } of asked) {
      const value = loadedValue(() => (tag.isNullObject ? undefined : tag.value));
      if (value !== expected) unproven++;
    }
  }
  if (unproven)
    trace("group", "late grouping: shapes without this draw's proof stay loose", {
      index: chart.index,
      unproven,
      of: chart.ids.length,
    });
  return unproven === 0;
}

/** Queue the group of the chart's shapes, resolved by id off a slide handle taken in this batch. */
function queueGroup(chart: LateChart, getSlide: SlideThunk): PowerPoint.Shape {
  const shapes = getSlide().shapes as unknown as {
    getItemOrNullObject(id: string): PowerPoint.Shape;
    addGroup(items: PowerPoint.Shape[]): PowerPoint.Shape;
  };
  const group = shapes.addGroup(chart.ids.map((id) => shapes.getItemOrNullObject(id)));
  group.name = GROUP_NAME;
  applyAltText(group, chart.opts);
  return group;
}

/** Take the group apart again after its config did not land: the chart is the loose chart it was, anchor tags untouched. */
async function undoTheGroup(
  context: PowerPoint.RequestContext,
  group: PowerPoint.Shape,
  chart: LateChart,
): Promise<boolean> {
  try {
    const g = group as unknown as { group?: { ungroup(): void } };
    g.group?.ungroup();
    await boundedSync(context, "taking the late group apart again");
    return true;
  } catch (err) {
    trace("group", "late grouping: the group could not be taken apart again", {
      index: chart.index,
      error: errorText(err),
    });
    return false;
  }
}

/** Best effort: the anchor's chart tags and the parts' owner tags, taken off the members of the group now holding the chart. */
async function dropTheOldTags(
  context: PowerPoint.RequestContext,
  groupId: string,
  chart: LateChart,
  getSlide: SlideThunk,
) {
  try {
    const members = (
      getSlide().shapes.getItemOrNullObject(groupId) as unknown as {
        group: { shapes: PowerPoint.ShapeCollection };
      }
    ).group.shapes;
    members.load("items/id");
    await boundedSync(context, "listing the late group's members");
    for (const m of members.items ?? []) {
      const id = loadedValue(() => m.id);
      const tags = (m as unknown as { tags: { delete(key: string): void } }).tags;
      if (id === chart.anchorId) for (const key of ANCHOR_TAGS) tags.delete(key);
      else if (id && chart.ids.includes(id)) tags.delete(CHART_OWNER_TAG);
    }
    await boundedSync(context, "taking the old tags off the late group's members");
  } catch (err) {
    trace("group", "late grouping: the old tags stay on the members (stale, not wrong)", {
      index: chart.index,
      error: errorText(err),
    });
  }
}

/** One chart, in one fresh context: grouped and tagged, HELD where a group may hold it without its config, or undefined (loose, as it was). */
async function groupOne(context: PowerPoint.RequestContext, chart: LateChart, writeTags: WriteGroupTags) {
  const getSlide: SlideThunk = () => context.presentation.slides.getItemOrNullObject(chart.slideId);
  if (!(await slideListsAll(context, chart, getSlide))) return undefined;
  if (!(await everyShapeIsProvenOurs(context, chart, getSlide))) return undefined;
  const group = queueGroup(chart, getSlide);
  try {
    await boundedSync(context, "grouping the chart late");
  } catch (err) {
    // Not answered is not refused: the group may still form, round the anchor that holds the only config.
    if (isTimeout(err)) return HELD;
    trace("group", "late grouping: the host refused the group", { index: chart.index, error: errorText(err) });
    return undefined;
  }
  return tagTheGroup(context, group, chart, writeTags, getSlide);
}

/** The most groups on a slide whose members are read to find the one holding a chart: a slide with more is not searched. */
const MOST_GROUPS_LOOKED_AT = 60;

/**
 * The group whose members are EXACTLY the shapes the chart drew, when exactly one is and its anchor member still holds the chart's
 * draw nonce (identity by id and nonce, never by name). A group that holds the chart AND other shapes (a caption the person grouped
 * with it) is not the chart: tagged, its next Update would delete the rest. Undefined for every other answer, a slide that would
 * not list included.
 */
async function groupHolding(
  context: PowerPoint.RequestContext,
  chart: LateChart,
  getSlide: SlideThunk,
): Promise<string | undefined> {
  const shapes = getSlide().shapes;
  shapes.load("items/id,items/type");
  await boundedSync(context, "looking for a group that holds the chart's shapes");
  const groups = (shapes.items ?? []).filter((sh) => String(loadedValue(() => sh.type)).toLowerCase() === "group");
  if (!groups.length || groups.length > MOST_GROUPS_LOOKED_AT) return undefined;
  const members = groups.map((g) => {
    const list = (g as unknown as { group: { shapes: PowerPoint.ShapeCollection } }).group.shapes;
    list.load("items/id");
    return list;
  });
  await boundedSync(context, "listing the members of the groups on the slide");
  const holding = groups.filter((_, k) => {
    const listed = (members[k].items ?? []).map((m) => loadedValue(() => m.id));
    const ids = new Set(listed);
    return listed.length === chart.ids.length && ids.size === listed.length && chart.ids.every((id) => ids.has(id));
  });
  if (holding.length !== 1) return undefined;
  const anchor = (members[groups.indexOf(holding[0])].items ?? []).find(
    (m) => loadedValue(() => m.id) === chart.anchorId,
  );
  const nonce = anchor?.tags.getItemOrNullObject(CHART_DRAW_TAG);
  nonce?.load("value");
  await boundedSync(context, "proving the group's anchor is this draw's");
  const held = nonce ? loadedValue(() => (nonce.isNullObject ? undefined : nonce.value)) : undefined;
  return held === chart.nonce ? loadedValue(() => holding[0].id) : undefined;
}

/** A group holds the chart and its config did not land on it: the anchor inside still holds the config, and nothing tells the two apart. */
const HELD = { held: true } as const;

/** One chart whose grouping sync was not answered, in one fresh context: tagged through the group that landed, HELD, or undefined. */
async function adoptOne(context: PowerPoint.RequestContext, chart: LateChart, writeTags: WriteGroupTags) {
  const getSlide: SlideThunk = () => context.presentation.slides.getItemOrNullObject(chart.slideId);
  const id = await groupHolding(context, chart, getSlide);
  if (!id) return undefined;
  const group = getSlide().shapes.getItemOrNullObject(id);
  trace("group", "the group the unanswered grouping sync made is on the slide: tagging it", {
    index: chart.index,
    group: id,
  });
  return tagTheGroup(context, group, chart, writeTags, getSlide, false);
}

/**
 * A group that holds the whole chart is made its anchor: tagged like any group, the anchor's own tags dropped.
 * When its config did not land: a group THIS stage made is taken apart again (HELD when the host would not); a group found on the slide (a person's, or one a
 * sync made) is left as it is, nothing here made it, and is HELD.
 */
async function tagTheGroup(
  context: PowerPoint.RequestContext,
  group: PowerPoint.Shape,
  chart: LateChart,
  writeTags: WriteGroupTags,
  getSlide: SlideThunk,
  madeHere = true,
): Promise<LateGrouped | typeof HELD | undefined> {
  const wrote = await writeTags(context, group, chart, getSlide);
  const target = targetRef(group);
  if (!wrote.tagged || !target) {
    if (!madeHere) {
      trace("group", "late grouping: the group's config did not land — leaving the group as it is", {
        index: chart.index,
      });
      return HELD;
    }
    // Grouped and carrying no config: the chart must not be left worse than loose-with-config.
    trace("group", "late grouping: the group's config did not land — taking it apart", { index: chart.index });
    return (await undoTheGroup(context, group, chart)) ? undefined : HELD;
  }
  await dropTheOldTags(context, target.id, chart, getSlide);
  trace("group", "grouped the loose chart late, in a context of its own", {
    index: chart.index,
    drew: chart.ids.length,
    group: target.id,
  });
  return { target, ...(wrote.nonce ? { nonce: wrote.nonce } : {}) } satisfies LateGrouped;
}

/**
 * For charts whose grouping sync was never answered: look, in a context of its own, whether a group now holds the chart's shapes
 * (the sync landed after all), and if so write the config and the other chart tags on that group. Nothing is grouped here, so
 * a chart can never end as two groups, and a group found here is never taken apart, whoever made it. Answers the charts that ended
 * grouped and tagged (`found`, by index) and the ones whose state is not known (`unsure`): a group holds the chart and its config
 * did not land on it, or the host did not answer a look (the first look that times out ends the asking, as a silent host would
 * otherwise cost one full deadline per chart, and the charts not asked are unsure). A look the host REFUSED does not stop the others.
 * Never throws.
 */
export async function adoptLateGroups(
  charts: LateChart[],
  writeTags: WriteGroupTags,
): Promise<{ found: Map<number, LateGrouped>; unsure: Set<number> }> {
  const found = new Map<number, LateGrouped>();
  const unsure = new Set<number>();
  if (!charts.length || !supports("1.8")) return { found, unsure };
  let silent = false;
  charts.forEach((chart, k) => {
    if (k >= MAX_LATE_CHARTS) unsure.add(chart.index);
  });
  for (const chart of charts.slice(0, MAX_LATE_CHARTS)) {
    if (silent) {
      unsure.add(chart.index);
      continue;
    }
    try {
      const got = await ppRun((context) => adoptOne(context, chart, writeTags));
      if (got && "held" in got) unsure.add(chart.index);
      else if (got) found.set(chart.index, got);
    } catch (err) {
      trace("group", "looking for the late group faulted", { index: chart.index, error: errorText(err) });
      if (isTimeout(err)) {
        silent = true;
        unsure.add(chart.index);
      }
    }
  }
  return { found, unsure };
}

/**
 * Try to group each loose chart once more, in a context of its own. Answers the charts that ended grouped and tagged, by index;
 * every other chart is left exactly as it was, but for one a group may hold without its config: `onHeld` is told of it, and no more
 * are tried. Never throws.
 */
export async function groupLate(
  charts: LateChart[],
  writeTags: WriteGroupTags,
  onHeld: (index: number) => void,
): Promise<Map<number, LateGrouped>> {
  const out = new Map<number, LateGrouped>();
  if (!charts.length || !supports("1.8")) return out;
  for (const chart of charts.slice(0, MAX_LATE_CHARTS)) {
    try {
      const got = await ppRun((context) => groupOne(context, chart, writeTags));
      if (got && "held" in got) {
        onHeld(chart.index);
        break;
      }
      if (got) out.set(chart.index, got);
    } catch (err) {
      trace("group", "late grouping: the attempt faulted and the chart stays loose", {
        index: chart.index,
        error: errorText(err),
      });
      // A host that did not answer one chart will not answer the next: the rest stay loose, as they were.
      if (isTimeout(err)) break;
    }
  }
  return out;
}
