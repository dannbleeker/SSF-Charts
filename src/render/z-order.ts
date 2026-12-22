/**
 * Keeping a redrawn chart where it sat in the slide's stack.
 *
 * An update that redraws deletes the old shapes and draws new ones, and a new shape lands on
 * TOP of the slide, so a chart a user had put behind their callout came back in front of it.
 * This remembers the slide's order before the first delete, and after the redraw is grouped and
 * tagged brings every shape that was above the chart back to the front, in its old order, so the
 * new chart sits where the old one did.
 *
 * WHAT IS RELIED ON, and not verified on a real host: `slide.shapes.items` lists shapes in
 * z-order, bottom first (`Shape.zOrderPosition`, "0 representing the bottom of the order stack",
 * is documented; the collection's order is read as the same thing), and `Shape.setZOrder`
 * (PowerPointApi 1.8, `@types/office-js`: `ShapeZOrder.bringToFront`) is queued with the rest of a
 * batch. Both are 1.8, which the manifest's 1.10 floor guarantees (`supports` is a guard, not a branch a user reaches); when anything here throws, the chart stays where it
 * landed, which is what every redraw did before: a z-order is never worth failing an update over.
 *
 * BOUNDED: up to three syncs per slide that had a chart redrawn (the read before, the read after and
 * the moves; two when nothing moves), and no more than `MOST_MOVES` shapes moved on a slide; past that the chart stays on top.
 * A slide listing more than `MOST_SHAPES` shapes is not restored at all: its order is dropped right
 * after the first read, so the second read and the order work are never done. What remains is
 * linear in the slide's shapes (sets and maps, no `includes` or `findIndex` per shape).
 *
 * WHERE THE CHART LANDS comes from the shapes the update DELETED (`replacedChart`'s `oldIds`), never
 * from the anchor's raw parts list: the lowest place a deleted shape held is the slot, and a listed
 * shape the host still lists (one the owner check left alive) does not steer beside a deleted one.
 */
import { trace } from "../core/trace";
import { boundedSync } from "./host-deadline";
import { supports } from "./host-support";
import { loadedValue } from "./office-proxy-read";

/** The most shapes brought to the front on one slide to restore an order. */
export const MOST_MOVES = 300;

/**
 * The most shapes a slide may hold for its order to be restored at all. MOST_MOVES caps the
 * moves, but only after the order was read and worked out, and a slide of tens of thousands of
 * shapes (a deck we did not write can hold any number) made that work the cost of an Update.
 * Past this the order is not remembered, so there is no second read and nothing to compute:
 * the chart stays on top, as it did before this file existed. A real slide holds tens.
 */
export const MOST_SHAPES = 5000;

/** One chart's redraw: the ids it replaced and the ids of what replaced them. */
export interface Replaced {
  oldIds: string[];
  newIds: string[];
}

/**
 * The slide's order as it should be once each replaced chart's new shapes stand where its old ones did.
 *
 * `original` is the order before the redraw and `current` the order after. A replaced chart's
 * new shapes go (in the order they hold now) at the lowest place any of its old shapes had; old
 * shapes the host still lists stay where they were; anything else new goes last, as it is now.
 */
export function desiredOrder(original: string[], current: string[], replaced: Replaced[]): string[] {
  const now = new Set(current);
  const rank = new Map(current.map((id, i) => [id, i]));
  const gone = new Set(replaced.flatMap((r) => r.oldIds).filter((id) => !now.has(id)));
  // Each id's place before the redraw, built once: one lookup per old id, not a scan of `original`.
  const placeOf = new Map<string, number>();
  original.forEach((id, at) => {
    if (!placeOf.has(id)) placeOf.set(id, at);
  });
  // The slot is the lowest place a shape that is GONE had. A listed shape the host still lists
  // survived the redraw, so beside one that is gone it must not steer where the chart lands (a
  // list is deck content: one naming the slide's bottom shape would bury the chart under all).
  // Only when none of a chart's old shapes is gone (the host refused the delete) do the listed
  // ones set the slot, as they always did.
  const lowest = (ids: string[], only: (id: string) => boolean) => {
    let at = -1;
    for (const id of ids) {
      const p = only(id) ? placeOf.get(id) : undefined;
      if (p !== undefined && (at < 0 || p < at)) at = p;
    }
    return at;
  };
  const slotOf = new Map<number, Replaced>();
  for (const r of replaced) {
    let at = lowest(r.oldIds, (id) => gone.has(id));
    if (at < 0) at = lowest(r.oldIds, () => true);
    if (at >= 0 && !slotOf.has(at)) slotOf.set(at, r);
  }
  const out: string[] = [];
  const placed = new Set<string>();
  const put = (id: string) => {
    if (now.has(id) && !placed.has(id)) {
      placed.add(id);
      out.push(id);
    }
  };
  original.forEach((id, at) => {
    const r = slotOf.get(at);
    if (r) [...r.newIds].sort((a, b) => (rank.get(a) ?? 0) - (rank.get(b) ?? 0)).forEach(put);
    if (!gone.has(id)) put(id);
  });
  current.forEach(put);
  return out;
}

/** What to bring to the front, in order: from the first place the order differs. */
export function movesFor(current: string[], desired: string[]): string[] {
  let at = 0;
  while (at < desired.length && current[at] === desired[at]) at++;
  return desired.slice(at);
}

/** The z-order bookkeeping of one update batch. */
export class ZOrderPlan {
  private readonly before = new Map<string, string[] | undefined>();
  private readonly slides = new Map<string, () => PowerPoint.Slide>();
  private readonly replaced = new Map<string, Map<number, Replaced>>();

  /** Read the slide's order, once per slide per batch, before the first of its charts is deleted. */
  async remember(context: PowerPoint.RequestContext, slideId: string, getSlide: () => PowerPoint.Slide): Promise<void> {
    if (this.before.has(slideId)) return;
    this.slides.set(slideId, getSlide);
    this.before.set(slideId, undefined);
    if (!supports("1.8")) return;
    try {
      const ids = await readOrder(context, getSlide());
      if (ids && ids.ids.length > MOST_SHAPES) {
        trace("draw", "too many shapes on the slide to restore its z-order; a redrawn chart will land on top", {
          slideId,
          shapes: ids.ids.length,
        });
        return;
      }
      this.before.set(slideId, ids?.ids);
    } catch (err) {
      trace("draw", "the slide's z-order could not be read; a redrawn chart will land on top", { slideId, err });
    }
  }

  /**
   * Whether the slide's listing from before the batch's first delete held `anchorId`; `undefined` when the order was not read
   * (a host below 1.8, a listing past the cap), which proves nothing.
   */
  anchorSeenBefore(slideId: string, anchorId: string): boolean | undefined {
    return this.before.get(slideId)?.includes(anchorId);
  }

  /**
   * Chart `chart` of the batch has had its old shapes deleted and drawn again; the new ones are named once tagged.
   * `oldIds` are the ids the update DELETED (the anchor and the parts it judged its own), not the chart's raw parts tag.
   */
  replacedChart(chart: number, slideId: string, oldIds: string[]): void {
    const forSlide = this.replaced.get(slideId) ?? new Map<number, Replaced>();
    forSlide.set(chart, { oldIds, newIds: [] });
    this.replaced.set(slideId, forSlide);
  }

  /** The ids of the shapes chart `chart` stands as now: its group, or its anchor and parts. */
  nowStandsAs(chart: number, ids: string[]): void {
    for (const forSlide of this.replaced.values()) {
      const r = forSlide.get(chart);
      if (r) r.newIds = ids;
    }
  }

  /** Name the shapes each redrawn chart stands as now (`placed`: batch index to `tagged` index), then restore. Never throws. */
  async finish(
    context: PowerPoint.RequestContext,
    placed: Map<number, number>,
    tagged: { target?: { id: string }; partIds?: string[] }[],
  ): Promise<void> {
    for (const [chart, at] of placed) {
      const t = tagged[at];
      if (t?.target) this.nowStandsAs(chart, [t.target.id, ...(t.partIds ?? [])]);
    }
    await this.restore(context);
  }

  /** Put every slide's redrawn charts back in the stack. Never throws. */
  async restore(context: PowerPoint.RequestContext): Promise<void> {
    for (const [slideId, byChart] of this.replaced) {
      const replaced = [...byChart.values()];
      const original = this.before.get(slideId);
      const getSlide = this.slides.get(slideId);
      if (!original || !getSlide || !replaced.some((r) => r.newIds.length)) continue;
      try {
        const now = await readOrder(context, getSlide());
        if (!now) continue;
        const moves = movesFor(now.ids, desiredOrder(original, now.ids, replaced));
        if (!moves.length) continue;
        if (moves.length > MOST_MOVES) {
          trace("draw", "too many shapes above the chart to restore its z-order; it stays on top", {
            slideId,
            moves: moves.length,
          });
          continue;
        }
        for (const id of moves) now.byId.get(id)?.setZOrder("BringToFront");
        await boundedSync(context, "restoring the redrawn chart's place in the slide's stack");
      } catch (err) {
        trace("draw", "the redrawn chart's z-order could not be restored; it stays on top", { slideId, err });
      }
    }
  }
}

/** The slide's top-level shape ids, bottom first, with the handles they were listed through. */
async function readOrder(
  context: PowerPoint.RequestContext,
  slide: PowerPoint.Slide,
): Promise<{ ids: string[]; byId: Map<string, PowerPoint.Shape> } | undefined> {
  slide.shapes.load("items/id");
  await boundedSync(context, "reading the slide's shape order");
  const items = loadedValue(() => slide.shapes.items);
  if (!items) return undefined;
  const byId = new Map<string, PowerPoint.Shape>();
  const ids: string[] = [];
  for (const s of items) {
    const id = loadedValue(() => s.id);
    if (typeof id !== "string") return undefined; // a listing with a shape we cannot name is no order to restore
    ids.push(id);
    byId.set(id, s);
  }
  return { ids, byId };
}
