import { clampDim, DEFAULT_SIZE } from "../core/chart";
import { placeChart, type Placement } from "../core/placement";
import type { ChartConfig } from "../core/types";
import { getSlideShapeBounds, slideSize } from "../render/powerpoint";

/**
 * Where a new chart goes on the current slide: the cascade offset a run of
 * inserts steps along, and the collision-aware placement against what the slide
 * already holds. `insertOffset` is module state and a single instance — every
 * insert path (one chart, a batch) advances the same cascade.
 */

/** Cascading default insert position so repeated inserts don't pile up. */
let insertOffset = 0;

/** Where a chart starts on a slide, before anything on it moves it. */
export const INSERT_ORIGIN = { left: 60, top: 90 };

/** Where a new chart went, at what size, and whether the rule had to move or shrink it. */
export interface Placed {
  left: number;
  top: number;
  width: number;
  height: number;
  shrunk?: boolean;
  moved?: Placement["moved"];
}

/**
 * Where a NEW chart goes on the slide the user is looking at, and at what size.
 * Shared by the single insert and the batch insert's fallback, so the two cannot
 * disagree about what "placed" means.
 *
 * Beside or below whatever is already on the slide, shrunk into the space left if
 * it will not fit at full size. A fixed 14pt cascade against a 480x300 chart
 * overlapped the previous one by better than 90%, which is what "they are built
 * on top of each other" looked like. The cascade survives as the last resort, for
 * a slide with room in neither direction.
 *
 * The slide's real size, not an assumed one: whether a second chart can sit
 * beside the first is entirely a question about the width, and a 4:3 deck is
 * 240pt narrower than the 16:9 this used to take for granted.
 *
 * A host that will not describe the slide gets the cascade, and gets it HERE
 * rather than inside `placeChart`. `placeChart` cannot tell the difference: an
 * empty `occupied` means "there is room everywhere", so `placeBeside` succeeds on
 * its first pass and returns the origin unmoved, and its `fallback` argument is
 * never reached. Two inserts onto a slide the host would not read therefore
 * landed on exactly the same point — the pile this whole rule exists to prevent,
 * and worse than the fixed cascade it replaced. A real host refused every shape
 * read on a whole deck.
 *
 * The ENGINE's clamp, not `??`. A config arrives from the JSON box, a saved
 * template, a shape tag written in another deck and the skill's caller, so
 * `width` is a number in the types and anything at all in practice — `??` passes
 * NaN, Infinity, 0 and negatives straight through. `placeChart` then shrinks a
 * NaN width to fit and hands back 882 points, which is wider than the slide and
 * finite enough to survive every check after it.
 *
 * `occupied` is handed back for the slow-insert offer, which prices the slide
 * from the read this already made. `null` means the host would not say.
 */
export async function placeOnCurrentSlide(
  cfg: ChartConfig,
): Promise<{ at: Placed; occupied: Awaited<ReturnType<typeof getSlideShapeBounds>> }> {
  const size = {
    width: clampDim(cfg.width, DEFAULT_SIZE.width),
    height: clampDim(cfg.height, DEFAULT_SIZE.height),
  };
  const occupied = await getSlideShapeBounds();
  const cascade = { left: INSERT_ORIGIN.left + insertOffset, top: INSERT_ORIGIN.top + insertOffset };
  const at: Placed = occupied
    ? placeChart(occupied, size, INSERT_ORIGIN, cascade, await slideSize())
    : { ...cascade, ...size, shrunk: false, moved: "cascade" };
  insertOffset = (insertOffset + 14) % 84;
  return { at, occupied };
}
