/**
 * Write, on every part an ungrouped chart drew, which chart drew it.
 *
 * See `CHART_OWNER_TAG` for what the tag is and `parts-named.ts` for how Update
 * reads it. This is the writing half: after the config tag has committed the
 * anchor's id is known (it is loaded in that same sync), and the part ids are the
 * ones the parts tag lists, so each part is tagged with the anchor's id.
 *
 * BY ID, THROUGH A FRESH SLIDE HANDLE, IN ITS OWN SYNCS. The creation proxies are
 * a sync or more old by now and the web host rewrites an old proxy into
 * `shapes.getItem(id)` and refuses it; a by-id lookup off a handle taken now is
 * the route the repair pass already tags through. It is its own sync, never the
 * config tag's or the origin tag's: a refused write rejects the whole sync, and a
 * chart must not lose its config because a part would not take a tag.
 *
 * BEST EFFORT, AND SAFE WHEN IT FAILS. A part that carries no owner is one the
 * update treats as drawn by an older build: it is deleted only by a chart whose
 * list nobody else names, as before. So a refused write costs the owner proof for
 * the chart concerned and nothing else, and is traced, never thrown. The writes
 * stop at the first refused sync: a host that refused one will refuse the next.
 *
 * A GROUPED CHART HAS NO PARTS TO TAG. Its shapes are members of the group, which
 * Update deletes whole by reading the group; no list names them, so none of this
 * runs for it.
 */
import { trace } from "../core/trace";
import { CHART_OWNER_TAG } from "./chart-tags";
import { boundedSync } from "./host-deadline";
import { errorText } from "./office-error-text";
import { targetRef, type SlideThunk } from "./render-types";
import { supports } from "./host-support";

/** The most tag writes one sync carries; a chart of thousands of shapes is tagged over several, like it was drawn. */
export const OWNER_WRITES_PER_SYNC = 40;

/** A chart's parts, to be tagged with its anchor's id. */
interface OwnerWrite {
  getSlide: SlideThunk;
  anchorId: string;
  partIds: string[];
}

/** The ids a parts tag value lists; the value is one this build wrote, but a malformed one is simply no list. */
function listedIds(json: string | undefined): string[] {
  if (!json) return [];
  try {
    const ids: unknown = JSON.parse(json);
    return Array.isArray(ids) ? ids.filter((id): id is string => typeof id === "string" && id.length > 0) : [];
  } catch {
    return [];
  }
}

/**
 * Tag the parts of each ungrouped chart whose config tag committed with its anchor's id.
 *
 * `tagTargets[i]` is chart i's anchor, loaded by the config write's sync;
 * `partsJson[i]` is the parts tag value written for it; `committed` holds the
 * charts whose config tag landed. A chart missing any of the three is skipped.
 */
export async function tagPartsWithTheirOwner(
  context: PowerPoint.RequestContext,
  items: { getSlide: SlideThunk }[],
  tagTargets: (PowerPoint.Shape | undefined)[],
  partsJson: (string | undefined)[],
  committed: ReadonlySet<number>,
): Promise<void> {
  if (!supports("1.3")) return;
  const writes: OwnerWrite[] = [];
  items.forEach((it, i) => {
    const anchorId = committed.has(i) ? targetRef(tagTargets[i])?.id : undefined;
    const partIds = listedIds(partsJson[i]);
    if (anchorId && partIds.length) writes.push({ getSlide: it.getSlide, anchorId, partIds });
  });
  const ops = writes.flatMap((w) => w.partIds.map((id) => ({ w, id })));
  if (!ops.length) return;
  let written = 0;
  try {
    for (let from = 0; from < ops.length; from += OWNER_WRITES_PER_SYNC) {
      const shapes = new Map<OwnerWrite, PowerPoint.ShapeCollection>();
      for (const { w, id } of ops.slice(from, from + OWNER_WRITES_PER_SYNC)) {
        if (!shapes.has(w)) shapes.set(w, w.getSlide().shapes);
        shapes.get(w)!.getItemOrNullObject(id).tags.add(CHART_OWNER_TAG, w.anchorId);
      }
      await boundedSync(context, "writing which chart drew each part");
      written = Math.min(ops.length, from + OWNER_WRITES_PER_SYNC);
    }
  } catch (err) {
    trace("group", "parts could not be tagged with their chart — they update by the older rules", {
      charts: writes.length,
      parts: ops.length,
      written,
      error: errorText(err),
    });
  }
}
