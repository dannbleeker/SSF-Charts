/**
 * Write, on every part an ungrouped chart drew, which chart drew it.
 *
 * See `CHART_OWNER_TAG` for what the tag is and `parts-named.ts` for how Update
 * reads it. This is the writing half: after the config tag has committed the
 * anchor's id is known (it is loaded in that same sync), and the part ids are the
 * ones the parts tag lists. Two things are written: a random NONCE on the anchor
 * (`CHART_DRAW_TAG`), and on each part the owner `<anchorId>:<nonce>`.
 *
 * WHY A NONCE. The id alone could be held by another shape: a shape's id is freed
 * when it is deleted, a Ctrl+D copy keeps parts that name the deleted original, and
 * a chart pasted onto the slide keeps its file's id when that id is free. A part is
 * the updating chart's only when its owner names that chart's id AND the nonce the
 * chart's anchor holds now. The nonce is new for every draw: a chart that
 * lands on a freed id has none or another. It is written on the anchor in the config tag's own sync (`group-tag.ts`),
 * and parts are tagged only for a chart whose config sync landed, so no part is ever tagged with a nonce its anchor
 * does not hold. A chart that arrives here without one (a caller that wrote none) is given a fresh one, written
 * FIRST and in its own sync; a chart whose nonce write is refused gets no part tags and updates by the older rules. A redraw makes a new anchor, so it
 * makes a new nonce, and what the redraw deletes is judged against the OLD anchor's
 * nonce, read before the delete (`parts-named.ts`).
 *
 * BY ID, THROUGH A FRESH SLIDE HANDLE, IN ITS OWN SYNCS. The creation proxies are
 * a sync or more old by now and the web host rewrites an old proxy into
 * `shapes.getItem(id)` and refuses it; a by-id lookup off a handle taken now is
 * the route the repair pass already tags through. It is its own sync, never the
 * config tag's or the origin tag's: a refused write rejects the whole sync, and a
 * chart must not lose its config because a part would not take a tag.
 *
 * BEST EFFORT, SAFE WHEN IT FAILS, AND A REFUSAL COSTS ONLY ITS OWN CHART. A part
 * that carries no owner is one the update treats as drawn by an older build: it is
 * deleted only by a chart whose list nobody else names, as before. Charts share a
 * sync to keep the count down, so a refused sync cannot say which chart it was
 * about: each chart in it is asked again alone, and only a chart whose own sync is
 * refused loses its owner proof (traced, never thrown). A host that never answers
 * stops the lot: silence is a fact about the host, not about one chart.
 *
 * A GROUPED CHART HAS NO PARTS TO TAG. Its shapes are members of the group, which
 * Update deletes whole by reading the group; no list names them, so none of this
 * runs for it. Its anchor gets its nonce the same way, with its config tag,
 * for the edit target's proof of the anchor (`anchor-proof.ts`).
 */
import { trace } from "../core/trace";
import { CHART_DRAW_TAG, CHART_OWNER_TAG } from "./chart-tags";
import { boundedSync, isTimeout } from "./host-deadline";
import { errorText } from "./office-error-text";
import { targetRef, type SlideThunk } from "./render-types";
import { supports } from "./host-support";

/** The most tag writes one sync carries; a chart of thousands of shapes is tagged over several, like it was drawn. */
export const OWNER_WRITES_PER_SYNC = 40;

/** A chart's parts, to be tagged with its anchor's id and nonce. */
interface OwnerWrite {
  /** The chart's place in the run, so the nonce it was given can be handed back. */
  index: number;
  /** The anchor already holds `nonce` (it was written with the config tag): only the parts are tagged with it. */
  onAnchor: boolean;
  getSlide: SlideThunk;
  anchorId: string;
  partIds: string[];
  nonce: string;
}

/** One queued tag write and the chart it belongs to. */
interface Op {
  w: OwnerWrite;
  queue: (shapes: PowerPoint.ShapeCollection) => void;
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

/** A fresh 128-bit nonce as hex, or undefined where the host has no secure random source (no owner is then written). */
export function newDrawNonce(): string | undefined {
  const c = (globalThis as { crypto?: Crypto }).crypto;
  if (!c || typeof c.getRandomValues !== "function") return undefined;
  const bytes = c.getRandomValues(new Uint8Array(16));
  return Array.from(bytes, (b) => b.toString(16).padStart(2, "0")).join("");
}

/** The value a part of this chart carries. */
export const ownerValue = (anchorId: string, nonce: string): string => `${anchorId}:${nonce}`;

/**
 * Run the writes in syncs of `OWNER_WRITES_PER_SYNC`, and return the charts whose writes were refused.
 *
 * A refused sync is retried per chart, so one chart the host will not tag does not
 * take the rest of the batch with it. A chart that failed is skipped from then on.
 * Writing a tag twice is the same as writing it once, so a retry after a partial
 * commit is harmless. A timeout is not a refusal and is thrown.
 */
async function writeOps(context: PowerPoint.RequestContext, ops: Op[], what: string): Promise<Set<OwnerWrite>> {
  const failed = new Set<OwnerWrite>();
  const slides = (w: OwnerWrite, cache: Map<OwnerWrite, PowerPoint.ShapeCollection>) => {
    if (!cache.has(w)) cache.set(w, w.getSlide().shapes);
    return cache.get(w)!;
  };
  const send = async (batch: Op[]) => {
    const cache = new Map<OwnerWrite, PowerPoint.ShapeCollection>();
    for (const op of batch) op.queue(slides(op.w, cache));
    await boundedSync(context, what);
  };
  for (let from = 0; from < ops.length; from += OWNER_WRITES_PER_SYNC) {
    const batch = ops.slice(from, from + OWNER_WRITES_PER_SYNC).filter((op) => !failed.has(op.w));
    if (!batch.length) continue;
    try {
      await send(batch);
    } catch (err) {
      if (isTimeout(err)) throw err;
      for (const w of new Set(batch.map((op) => op.w))) {
        try {
          await send(batch.filter((op) => op.w === w));
        } catch (again) {
          if (isTimeout(again)) throw again;
          failed.add(w);
          trace("group", "a chart's parts could not be tagged with it — they update by the older rules", {
            anchor: w.anchorId,
            parts: w.partIds.length,
            error: errorText(again),
          });
        }
      }
    }
  }
  return failed;
}

/**
 * Tag the parts of each ungrouped chart whose config tag committed with its anchor's id and nonce.
 *
 * `tagTargets[i]` is chart i's anchor, loaded by the config write's sync;
 * `partsJson[i]` is the parts tag value written for it; `committed` holds the
 * charts whose config tag landed. A chart missing any of the three is skipped.
 *
 * `onAnchor` holds the nonces the config tag's own sync wrote on the anchors of the charts whose config committed
 * (`group-tag.ts`): such a chart's parts are tagged with that nonce and the anchor is not written again. Any other
 * chart is given a fresh nonce, written on its anchor first.
 *
 * Answers the nonce each chart's anchor now holds, by index: it is the target's `nonce` (`EditTarget.nonce`), what
 * tells the anchor from another chart that took its id. A chart whose nonce write was refused has none.
 */
export async function tagPartsWithTheirOwner(
  context: PowerPoint.RequestContext,
  items: { getSlide: SlideThunk }[],
  tagTargets: (PowerPoint.Shape | undefined)[],
  partsJson: (string | undefined)[],
  committed: ReadonlySet<number>,
  onAnchor: ReadonlyMap<number, string> = new Map(),
): Promise<Map<number, string>> {
  const written = new Map<number, string>();
  if (!supports("1.3")) return written;
  const writes: OwnerWrite[] = [];
  items.forEach((it, i) => {
    const anchorId = committed.has(i) ? targetRef(tagTargets[i])?.id : undefined;
    const partIds = listedIds(partsJson[i]);
    const held = onAnchor.get(i);
    const nonce = anchorId && partIds.length ? (held ?? newDrawNonce()) : undefined;
    if (anchorId && nonce)
      writes.push({ index: i, onAnchor: held !== undefined, getSlide: it.getSlide, anchorId, partIds, nonce });
  });
  if (!writes.length) return written;
  try {
    // The anchors first: a part is never tagged with a nonce its anchor does not hold.
    const anchorOps: Op[] = writes
      .filter((w) => !w.onAnchor)
      .map((w) => ({
        w,
        queue: (shapes) => shapes.getItemOrNullObject(w.anchorId).tags.add(CHART_DRAW_TAG, w.nonce),
      }));
    const noNonce = await writeOps(context, anchorOps, "writing the draw nonce on each chart");
    for (const w of writes) if (!noNonce.has(w)) written.set(w.index, w.nonce);
    const partOps: Op[] = writes
      .filter((w) => !noNonce.has(w))
      .flatMap((w) =>
        w.partIds.map((id) => ({
          w,
          queue: (shapes: PowerPoint.ShapeCollection) =>
            shapes.getItemOrNullObject(id).tags.add(CHART_OWNER_TAG, ownerValue(w.anchorId, w.nonce)),
        })),
      );
    await writeOps(context, partOps, "writing which chart drew each part");
  } catch (err) {
    trace("group", "parts could not be tagged with their chart — they update by the older rules", {
      charts: writes.length,
      error: errorText(err),
    });
  }
  return written;
}
