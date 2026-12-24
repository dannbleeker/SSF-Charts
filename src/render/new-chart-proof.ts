/**
 * IS THE NEW CHART ON THE SLIDE, AS A GROUP WITH ITS CONFIG? Asked before the old chart is deleted.
 *
 * A redraw deleted the old chart once the grouping and tag syncs had been ANSWERED, and an answer is not a landing: the addGroup sync
 * answered and the group never landed (40 loose, untagged shapes under a chart that was gone), or the config tag's sync answered, the
 * origin tag's stalled and the host rolled the earlier write back (one group, no tags). Both left a chart that exists nowhere in
 * editable form. So a FRESH context reads the slide first, and the old chart goes only when that read does not contradict the new one.
 *
 * POSITIVE EVIDENCE ONLY. "loose": the slide lists some of the chart's own shapes at top level and does not list the group, which a
 * landed group cannot do. "bare": it lists the group (or the anchor of a chart that is not grouped) and the config tag's KEY is not on
 * it (never the value: a tag may hold 32 MiB). No answer, a refusal, an empty or short listing, or an unread tag say nothing:
 * "unknown", and the caller goes on as before. A contradiction is believed only after reads on the draw's own schedule
 * (`settleTiming.pauses`, about 10 s) have all said it, because this host lists late. Read through the slide's listing, never by id.
 */
import { trace } from "../core/trace";
import { CHART_TAG } from "./chart-tags";
import { pauseMs, settleTiming } from "./draw-first";
import { queueSlideShapeCount, queueSlideShapeIds, shapeCountOf } from "./draw-debris";
import { boundedSync } from "./host-deadline";
import { ppRun } from "./host-run";
import { loadedItems, loadedValue } from "./office-proxy-read";
import { throwIfStopped, untilStopped } from "./run-stop";

/** One chart the draw made and the grouping and tagging are said to have finished. */
export interface NewChart {
  slideId: string;
  /** What names the chart now: its group, or its anchor when no group holds it. */
  shapeId: string;
  /** The ids of the shapes the draw made, which are top level while no group holds them. */
  drawnIds: string[];
  /** The config tag is expected on `shapeId`. */
  wantConfig: boolean;
}

/** What a read says of one chart: there (group, and config when wanted), loose (no group, own shapes at top level), bare (no config), or nothing. */
export type NewChartState = "there" | "loose" | "bare" | "unknown";

/** The most tag keys asked in one sync: the web host hangs on a load of more than about 50 items. */
const MOST_KEYS_PER_SYNC = 40;

interface Listed {
  ids: Set<string>;
  /** The listing's items by id, for the tag read that follows. */
  items: Map<string, PowerPoint.Shape>;
  whole: boolean;
}

/** One slide's listing as a fresh context answered it, or undefined when it did not answer. */
function listedOf(
  listing: PowerPoint.ShapeCollection | undefined,
  count: { value: number } | undefined,
): Listed | undefined {
  const items = listing ? loadedItems(listing) : undefined;
  if (!items) return undefined;
  const byId = new Map<string, PowerPoint.Shape>();
  for (const sh of items) {
    const id = loadedValue(() => sh.id);
    if (typeof id === "string" && id) byId.set(id, sh);
  }
  const n = shapeCountOf(count);
  return { ids: new Set(byId.keys()), items: byId, whole: n !== undefined && n === items.length && byId.size === n };
}

/** What one listing says of one chart before its tag is read: a verdict, or "check" when the group is listed and its config is wanted. */
function judgeListing(c: NewChart, listed: Listed | undefined): NewChartState | "check" {
  if (!listed) return "unknown";
  if (listed.ids.has(c.shapeId)) return c.wantConfig ? "check" : "there";
  const own = c.drawnIds.filter((id) => id !== c.shapeId && listed.ids.has(id));
  // A short or hollow listing is no evidence of what is missing from it: only a listing that agrees with the slide's own count is.
  return own.length && listed.whole ? "loose" : "unknown";
}

/** What a read saw of a chart's `shapeId`: listed by the slide, or absent from a listing that was whole (a short or empty one says nothing). */
export type SeenOnSlide = (chart: NewChart, seen: "listed" | "absent") => void;

/** One read, in a context of its own: the slide listings in one sync, then the config keys of the charts found, in as few as fit. Never throws. */
async function readOnce(charts: NewChart[], seen?: SeenOnSlide): Promise<NewChartState[]> {
  const states: NewChartState[] = charts.map(() => "unknown");
  try {
    return await ppRun(async (context) => {
      const slideIds = [...new Set(charts.map((c) => c.slideId))];
      const reads = new Map(
        slideIds.map((id) => {
          const slide = context.presentation.slides.getItemOrNullObject(id);
          slide.load("isNullObject");
          return [id, { slide, listing: queueSlideShapeIds(() => slide), count: queueSlideShapeCount(() => slide) }];
        }),
      );
      await boundedSync(context, "checking that the redrawn chart is on the slide");
      const listings = new Map<string, Listed | undefined>();
      for (const [id, r] of reads)
        listings.set(id, loadedValue(() => r.slide.isNullObject) !== true ? listedOf(r.listing, r.count) : undefined);
      const verdicts = charts.map((c) => judgeListing(c, listings.get(c.slideId)));
      for (const c of charts) {
        const listed = listings.get(c.slideId);
        if (listed?.ids.has(c.shapeId)) seen?.(c, "listed");
        else if (listed?.whole) seen?.(c, "absent");
      }
      const check = charts.map((_, i) => i).filter((i) => verdicts[i] === "check");
      for (let at = 0; at < check.length; at += MOST_KEYS_PER_SYNC) {
        const chunk = check.slice(at, at + MOST_KEYS_PER_SYNC);
        // Whether the config is THERE, never its text.
        const keys = chunk.map((i) => {
          const tag = listings
            .get(charts[i].slideId)!
            .items.get(charts[i].shapeId)!
            .tags.getItemOrNullObject(CHART_TAG);
          tag.load("key");
          return tag;
        });
        await boundedSync(context, "checking that the redrawn chart holds its config");
        chunk.forEach((i, k) => {
          const absent = loadedValue(() => keys[k].isNullObject);
          verdicts[i] = absent === undefined ? "unknown" : absent ? "bare" : "there";
        });
      }
      return verdicts.map((v): NewChartState => (v === "check" ? "unknown" : v));
    });
  } catch (err) {
    trace("draw", "the slide beside a redrawn chart could not be read to check it", {
      error: String((err as Error)?.message ?? err),
    });
    return states;
  }
}

/**
 * The state of each chart, believed. The first read is at once; a chart that reads "loose" or "bare" is read again, alone, on
 * `settleTiming.pauses`, and keeps that state only if no later read says "there" (a later read that did not answer does not take it
 * back). A Stop ends the wait by throwing: the caller leaves the old chart and clears the new one.
 */
export async function proveNewCharts(charts: NewChart[], patient = true, seen?: SeenOnSlide): Promise<NewChartState[]> {
  const states: NewChartState[] = charts.map(() => "unknown");
  if (!charts.length) return states;
  let todo = charts.map((_, i) => i);
  for (const [n, ms] of (patient ? settleTiming.pauses : settleTiming.pauses.slice(0, 1)).entries()) {
    if (ms) {
      throwIfStopped();
      if (
        await untilStopped(
          pauseMs(ms).then(() => false),
          true,
        )
      )
        throwIfStopped();
    }
    const read = await readOnce(
      todo.map((i) => charts[i]),
      seen,
    );
    todo.forEach((i, k) => {
      if (read[k] !== "unknown") states[i] = read[k];
    });
    todo = todo.filter((i) => states[i] === "loose" || states[i] === "bare");
    if (!todo.length) break;
    trace("draw", "the redrawn chart does not look whole on the slide yet", { read: n + 1, charts: todo.length });
  }
  return states;
}

/** What `groupAndTagAll` answers for one chart, as far as the Insert's check reads and rewrites it. */
interface InsertedAnswer {
  target?: { id: string; left: number; top: number };
  partIds?: string[];
  grouped?: boolean;
  tagged?: boolean;
  tagUnconfirmed?: true;
  bindingId?: string;
  nonce?: string;
  loose?: number;
  looseUngrouped?: true;
}

/** Where the anchor sits, read off the slide's listing; undefined when the listing did not answer for it. Never throws. */
async function anchorBox(slideId: string, anchorId: string): Promise<{ left: number; top: number } | undefined> {
  try {
    return await ppRun(async (context) => {
      const slide = context.presentation.slides.getItemOrNullObject(slideId);
      const shapes = slide.shapes;
      shapes.load("items/id,items/left,items/top");
      await boundedSync(context, "reading where the chart's first shape is");
      const anchor = (loadedItems(shapes) ?? []).find((sh) => loadedValue(() => sh.id) === anchorId);
      const left = anchor ? loadedValue(() => anchor.left) : undefined;
      const top = anchor ? loadedValue(() => anchor.top) : undefined;
      return typeof left === "number" && typeof top === "number" ? { left, top } : undefined;
    });
  } catch {
    return undefined;
  }
}

/**
 * AN INSERT'S GROUP, PROVEN ON THE SLIDE (one read, in a context of its own). A group the grouping sync answered and the slide does
 * not list, with the chart's own shapes loose at top level, is a group that never landed: the answer is rewritten to what a REFUSED
 * group answers (the anchor, its shapes loose, no config), so the Insert says so and its settle tags the anchor. Anything else,
 * including a read that did not answer, leaves the answer as it was.
 */
export async function insertedGroupOnTheSlide<T extends InsertedAnswer>(
  answer: T | undefined,
  made: { slideId: string | undefined; drawnIds: string[] },
): Promise<T | undefined> {
  const target = answer?.target;
  const { slideId, drawnIds } = made;
  if (!answer || !target || !answer.grouped || !slideId || drawnIds.length < 2) return answer;
  const [state] = await proveNewCharts([{ slideId, shapeId: target.id, drawnIds, wantConfig: false }]);
  if (state !== "loose") return answer;
  trace("insert", "the group the host answered for is not on the slide — the chart is loose shapes", {
    group: target.id,
    shapes: drawnIds.length,
  });
  const box = (await anchorBox(slideId, drawnIds[0])) ?? target;
  const { nonce: _nonce, bindingId: _binding, tagUnconfirmed: _unconfirmed, partIds: _parts, ...rest } = answer;
  return {
    ...rest,
    target: { id: drawnIds[0], left: box.left, top: box.top },
    grouped: false,
    tagged: false,
    loose: drawnIds.length - 1,
    looseUngrouped: true,
  } as T;
}
