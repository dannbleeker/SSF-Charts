/**
 * Proof that the slide at a deck index is still the slide a repair plan was written for.
 *
 * A reconcile plan is a list of POSITIONS, decided from a readback taken some round-trips ago. The pane does not lock the
 * deck while the repair runs, so a slide inserted, moved or deleted in between leaves every later index pointing at another
 * slide, and a write addressed by index lands on a slide the plan never looked at (a user's own, grouped and tagged as a
 * chart; or this slot's config on somebody else's lone group). Each step therefore re-reads, IN THE SAME `PowerPoint.run`
 * as the write it guards, what made the slide ours to touch, and writes nothing unless all of it still holds.
 *
 * The repair pass is the one place a slide is chosen by index: identity elsewhere is proven by shape id or draw nonce, never
 * by name. This is the proof the pass has instead, and it is the one `deleteSlide` always had.
 */
import { READBACK_TIMEOUT_MS } from "./host-timing";
import { boundedSync } from "./host-deadline";
import type { SlideSnapshot } from "../core/reconcile";
import { DEMO_SLOT_TAG } from "./chart-tags";
import { supports } from "./host-support";
import { loadedValue } from "./office-proxy-read";

/** A slot tag holds a number, a title and a run token. */
const MAX_SLOT_TAG_CHARS = 10_000;

/** The `{ i, title, run }` envelope `insertDemoDeck` writes into a slide's slot tag: its one reader, whatever the tag holds. */
export function parseSlotTag(raw: string): { i: number; title: string | null; run: string | null } | null {
  if (raw.length > MAX_SLOT_TAG_CHARS) return null;
  try {
    const parsed: unknown = JSON.parse(raw);
    if (!parsed || typeof parsed !== "object") return null;
    const { i, title, run } = parsed as { i?: unknown; title?: unknown; run?: unknown };
    if (typeof i !== "number" || !Number.isInteger(i) || i < 0) return null;
    return {
      i,
      title: typeof title === "string" ? title : null,
      run: typeof run === "string" ? run : null,
    };
  } catch {
    return null;
  }
}

/** What a step must find on the slide before it writes. */
export interface SlideProof {
  /** The slide as the readback profiled it. */
  expect: SlideSnapshot;
  /**
   * The top-level shape counts the slide may show now: the profiled one, and the ones this pass's own earlier steps on the
   * same slide leave behind (a stale banner removed is one fewer). Null once a step has regrouped the slide and its count
   * is no longer the profiled one; the slide id, slot tag and run are still proved.
   */
  counts: readonly number[] | null;
}

type TagProxy = { isNullObject: boolean; value: string; load(p?: string): void };

/**
 * Re-read the slide at `index` and say whether it is still the planned one. Answers the slide's shape collection, loaded
 * with `shapeProps`, so the caller's next step reads it without another sync; null is a refusal.
 *
 * Proves: the slide id (when the readback held one), the slot tag's item and run, and the top-level shape count. A slide
 * that gained shapes since the readback is one somebody has been working on. Anything the host does not answer is a
 * mismatch: an unloaded read throws here and the caller's own catch turns it into a refusal.
 *
 * ONE sync, the one every guarded step already paid to load the slide's shapes, so the check adds none.
 */
export async function proveSlide(
  context: PowerPoint.RequestContext,
  index: number,
  proof: SlideProof,
  shapeProps: string,
): Promise<PowerPoint.ShapeCollection | null> {
  const { expect } = proof;
  const slide = context.presentation.slides.getItemAt(index);
  const shapes = slide.shapes;
  shapes.load(shapeProps);
  if (expect.slideId !== undefined) slide.load("id");
  // LOAD the tag proxy, do not merely resolve it. A getItemOrNullObject proxy nobody loads takes no part in the sync, so
  // `isNullObject` is never populated and reading it throws PropertyNotLoaded (see CHART_PARTS_TAG).
  const tag = supports("1.3")
    ? (slide as unknown as { tags: { getItemOrNullObject(k: string): TagProxy } }).tags.getItemOrNullObject(
        DEMO_SLOT_TAG,
      )
    : null;
  tag?.load("value");
  await boundedSync(context, "checking the slide", READBACK_TIMEOUT_MS);
  if (expect.slideId !== undefined && loadedValue(() => slide.id) !== expect.slideId) return null;
  const slot = tag && !tag.isNullObject ? parseSlotTag(tag.value) : null;
  if ((slot?.i ?? null) !== expect.slot || (slot?.run ?? null) !== (expect.run ?? null)) return null;
  if (proof.counts && !proof.counts.includes(shapes.items.length)) return null;
  return shapes;
}
