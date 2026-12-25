/**
 * Whether the chart a redraw replaced CAME BACK, and taking it out again when it did.
 *
 * Real PowerPoint for the web, 2026-12-23 (docs/evidence/redraw-batches-rollback-cold-listing-2026-12-23.txt): a redraw deleted the old
 * chart and the sync that deleted it ANSWERED; the draw that followed timed out; and the host rolled the uncommitted delete back, so the
 * old chart was on the slide again beside whatever the fallback then drew. Nothing said so: the answer to the delete is not a commit.
 * (The 45 s the draw waited is the one thing that proves nothing, so what was read before it is not believed after it.)
 *
 * After the fallback has drawn, ask the slide in a context of its own, never the one that failed:
 *   - is a shape with the OLD anchor's id on the slide, and does it hold the OLD draw nonce (`CHART_DRAW_TAG`)? An id alone is not the
 *     old chart (a new shape can take a free id); the nonce is. A target without a nonce cannot be proven, and that is `"unknown"`.
 *   - if so, delete it, and the parts of an ungrouped chart that hold the old owner (`<anchorId>:<nonce>`), nothing else; then ask again
 *     in a sync of its own whether the anchor is gone. Only that answer says `"removed"`.
 * Never throws: a host that does not answer says `"unknown"`, which the note turns into "the old chart may still be under the new one".
 */
import { trace } from "../core/trace";
import { ppRun } from "./host-run";
import { boundedSync } from "./host-deadline";
import { loadedValue } from "./office-proxy-read";
import { errorText } from "./office-error-text";
import { CHART_DRAW_TAG, CHART_OWNER_TAG, readChartTagValues } from "./chart-tags";
import { ownerValue } from "./owner-tags";

/** `gone`: it is not on the slide (answered). `removed`: it was back and is gone again, confirmed. `still`: it was back and a delete did not take. `unknown`: nothing could be said. */
export type OldChartBack = "gone" | "removed" | "still" | "unknown";

/** What the old chart's target says of it: enough to prove a shape is that chart, never to find another. */
export interface OldChart {
  slideId: string;
  shapeId: string;
  nonce?: string;
  partIds?: string[];
}

/** The most parts looked at: a chart past this is a deck-wide case, and its parts are the sweep's business. */
const MOST_PARTS = 200;
/** The owner text those reads may receive (a real one is ~40 characters: 200 of them are 8 KB); a deck's own tags may hold 32 MiB. */
const PARTS_BUDGET = 64 * 1024;
const OWNER_SMALL = 256;

interface Found {
  there: boolean | undefined;
  mine: boolean;
  partsMine: string[];
}

async function lookForIt(chart: OldChart & { nonce: string }): Promise<Found> {
  return ppRun(async (context) => {
    const shapes = context.presentation.slides.getItemOrNullObject(chart.slideId).shapes;
    const anchor = shapes.getItemOrNullObject(chart.shapeId);
    anchor.load("id");
    const draw = anchor.tags.getItemOrNullObject(CHART_DRAW_TAG);
    draw.load("value");
    await boundedSync(context, "looking for the replaced chart's anchor");
    const there = loadedValue(() => (anchor.isNullObject ? false : true));
    const mine = there === true && loadedValue(() => (draw.isNullObject ? undefined : draw.value)) === chart.nonce;
    if (!mine) return { there, mine, partsMine: [] };
    // The deck's own parts list names the shapes: their owner text is read under a budget, a batch per sync.
    const want = ownerValue(chart.shapeId, chart.nonce);
    const ids = (chart.partIds ?? []).slice(0, MOST_PARTS);
    const partsMine: string[] = [];
    const notRead = await readChartTagValues<{ owner: PowerPoint.Tag }>(
      ids.map((id) => shapes.getItemOrNullObject(id)),
      () => boundedSync(context, "reading whose parts the replaced chart's were"),
      (i, { owner }) => {
        if (loadedValue(() => (owner.isNullObject ? undefined : owner.value)) === want) partsMine.push(ids[i]);
        return true;
      },
      undefined,
      (shape) => {
        const owner = shape.tags.getItemOrNullObject(CHART_OWNER_TAG);
        owner.load("value");
        return { owner };
      },
      { left: PARTS_BUDGET, small: OWNER_SMALL },
    );
    // A read the budget closed is a read that could not be made: nothing is said of the chart.
    return notRead ? { there: undefined, mine: false, partsMine: [] } : { there, mine, partsMine };
  });
}

async function takeItOut(chart: OldChart, partsMine: string[]): Promise<void> {
  await ppRun(async (context) => {
    const shapes = context.presentation.slides.getItemOrNullObject(chart.slideId).shapes;
    for (const id of [chart.shapeId, ...partsMine]) shapes.getItemOrNullObject(id).delete();
    await boundedSync(context, "taking the replaced chart back out");
  });
}

async function isItGone(chart: OldChart): Promise<boolean | undefined> {
  return ppRun(async (context) => {
    const anchor = context.presentation.slides
      .getItemOrNullObject(chart.slideId)
      .shapes.getItemOrNullObject(chart.shapeId);
    anchor.load("id");
    await boundedSync(context, "checking the replaced chart is gone");
    return loadedValue(() => anchor.isNullObject);
  });
}

export async function removeOldChartIfBack(chart: OldChart): Promise<OldChartBack> {
  if (!chart.nonce) return "unknown";
  try {
    const found = await lookForIt({ ...chart, nonce: chart.nonce });
    if (found.there === undefined) return "unknown";
    if (!found.mine) return "gone";
    trace("update", "the chart a redraw replaced came back (the host undid its delete): taking it out", {
      shapeId: chart.shapeId,
      parts: found.partsMine.length,
    });
    await takeItOut(chart, found.partsMine);
    const gone = await isItGone(chart);
    return gone === true ? "removed" : gone === false ? "still" : "unknown";
  } catch (err) {
    trace("update", "looking for the replaced chart failed", { error: errorText(err) });
    return "unknown";
  }
}
