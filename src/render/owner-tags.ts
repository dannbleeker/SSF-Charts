/**
 * Write, on every part an ungrouped chart drew, which chart drew it.
 *
 * See `CHART_OWNER_TAG` for the tag and `parts-named.ts` for how Update reads it. This is the writing half: a random
 * NONCE on the anchor (`CHART_DRAW_TAG`), and on each part the owner `<anchorId>:<nonce>`.
 *
 * WHY A NONCE. A shape id alone could be held by another shape: ids are freed on delete, and a Ctrl+D copy or a pasted
 * chart can keep an id that names a different chart. A part is the updating chart's only when its owner names that
 * chart's id AND the nonce its anchor holds now; the nonce is new for every draw. The nonce is normally written with the
 * config tag (`group-tag.ts`), and parts are tagged only for a chart whose config sync landed, so no part carries a
 * nonce its anchor lacks. A chart that arrives without one is given a fresh one, written FIRST in its own sync. A redraw
 * makes a new anchor and nonce; what it deletes is judged against the OLD anchor's nonce, read before the delete.
 *
 * BY ID, THROUGH A FRESH SLIDE HANDLE, IN ITS OWN SYNCS. The web host rewrites an old creation proxy into
 * `shapes.getItem(id)` and refuses it (measured). A refused write rejects the whole sync, and a chart must not lose its
 * config because a part would not take a tag, so these writes never share the config tag's sync.
 *
 * BEST EFFORT, AND A REFUSAL COSTS ONLY ITS OWN CHART. A part with no owner is treated as drawn by an older build. Charts
 * share a sync, so a refused sync cannot say which chart it was about: each chart in it is retried alone, and only a chart
 * whose own sync is refused loses its owner proof (traced, never thrown). A host that never answers stops the lot.
 *
 * A grouped chart has no parts to tag (Update deletes the group whole); only its anchor gets a nonce, with its config
 * tag, for the edit target's proof of the anchor (`anchor-proof.ts`).
 */
import { trace } from "../core/trace";
import { CHART_DRAW_TAG, CHART_OWNER_TAG } from "./chart-tags";
import { boundedSync, isTimeout } from "./host-deadline";
import { errorText } from "./office-error-text";
import { targetRef, type SlideThunk } from "./render-types";
import { supports } from "./host-support";

/** The most tag writes one sync carries. */
export const OWNER_WRITES_PER_SYNC = 40;

/** A chart's parts, to be tagged with its anchor's id and nonce. */
interface OwnerWrite {
  /** The chart's place in the run. */
  index: number;
  /** The anchor already holds `nonce` (written with the config tag): only the parts are tagged. */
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

/** The ids a parts tag value lists; a malformed value is no list. */
function listedIds(json: string | undefined): string[] {
  if (!json) return [];
  try {
    const ids: unknown = JSON.parse(json);
    return Array.isArray(ids) ? ids.filter((id): id is string => typeof id === "string" && id.length > 0) : [];
  } catch {
    return [];
  }
}

/** The nonces this page has made, numbered in the order they were made. */
const made = new Map<string, number>();

/** A mark in time, for `drawnSince`. */
export const drawMark = (): number => made.size;

/** Whether a nonce was made after `mark`: the draw it names is one made since. */
export const drawnSince = (mark: number, nonce: string | undefined): boolean => (made.get(nonce ?? "") ?? -1) >= mark;

/** A fresh 128-bit nonce as hex, or undefined where the host has no secure random source (no owner is then written). */
export function newDrawNonce(): string | undefined {
  const c = (globalThis as { crypto?: Crypto }).crypto;
  if (!c || typeof c.getRandomValues !== "function") return undefined;
  const bytes = c.getRandomValues(new Uint8Array(16));
  const nonce = Array.from(bytes, (b) => b.toString(16).padStart(2, "0")).join("");
  made.set(nonce, made.size);
  return nonce;
}

/** The value a part of this chart carries. */
export const ownerValue = (anchorId: string, nonce: string): string => `${anchorId}:${nonce}`;

/**
 * Run the writes in syncs of `OWNER_WRITES_PER_SYNC`, and return the charts whose writes were refused.
 *
 * A refused sync is retried per chart, and a chart that failed is skipped from then on. A retry after a partial commit is
 * harmless: writing a tag twice equals once. A timeout is not a refusal and is thrown.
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
 * `tagTargets[i]` is chart i's anchor, loaded by the config write's sync; `partsJson[i]` is the parts tag value written
 * for it; `committed` holds the charts whose config tag landed. A chart missing any of the three is skipped.
 *
 * `onAnchor` holds the nonces the config sync already wrote on anchors (`group-tag.ts`): those charts' parts are tagged
 * with that nonce and the anchor is not written again. Any other chart is given a fresh nonce, written first.
 *
 * Returns, by index, the nonce each chart's anchor now holds (`EditTarget.nonce`); a chart whose nonce write was
 * refused has none.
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
