import { clampDim, DEFAULT_SIZE } from "../core/chart";
import { MIN_HEIGHT, overlaps, placeChart, type Placement, type Rect } from "../core/placement";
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
 * An EMPTY body or content placeholder is not an obstacle: the chart fills it (a fresh "Title and
 * Content" slide), unless something already sits over it. An empty title still is one. Elements
 * come through here too, with `fill: false` and `fullSize: true`: only their position is taken, and they are never shrunk, so a place
 * that fits only scaled down is no place for them (`placeChart`).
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
  cfg: Pick<ChartConfig, "width" | "height">,
  opts: { origin?: { left: number; top: number }; fill?: boolean; fullSize?: boolean } = {},
): Promise<{ at: Placed; occupied: Rect[] | null }> {
  const origin = opts.origin ?? INSERT_ORIGIN;
  const size = {
    width: clampDim(cfg.width, DEFAULT_SIZE.width),
    height: clampDim(cfg.height, DEFAULT_SIZE.height),
  };
  const read = await getSlideShapeBounds();
  // AN EMPTY BODY PLACEHOLDER IS SPACE, NOT AN OBSTACLE. Counted as occupied, the stock "Title and
  // Content" slide left no room beside or below anything and every chart cascaded onto the title.
  // An empty TITLE is still an obstacle (the host read does not mark it `fillable`).
  const occupied = read && read.filter((r) => !r.fillable);
  const slot = opts.fill === false ? undefined : fillableSlot(read, occupied, await slideSize());
  const cascade = { left: origin.left + insertOffset, top: origin.top + insertOffset };
  let at: Placed;
  if (slot) at = { left: slot.left, top: slot.top, width: slot.width, height: slot.height };
  else if (occupied) at = placeChart(occupied, size, origin, cascade, await slideSize(), { fullSize: opts.fullSize });
  else at = { ...cascade, ...size, shrunk: false, moved: "cascade" };
  insertOffset = (insertOffset + 14) % 84;
  return { at, occupied };
}

/**
 * The empty body placeholder a chart fills, if the slide has one nothing sits on. It must be at least
 * the placement floor on both sides (a Comparison layout's 65pt "key message" box is a heading, not a
 * slot, and a chart in it is unreadable), a content slot beats a text body, and the largest wins,
 * reading order breaking a tie. Nothing big enough means normal placement. A chart already inserted over it makes it taken, so a second insert is placed
 * beside or below the first instead of on the same spot.
 */
function fillableSlot(
  read: Rect[] | null,
  occupied: Rect[] | null,
  slide: { width: number; height: number },
): Rect | undefined {
  if (!read || !occupied) return undefined;
  return read
    .filter(
      (r) =>
        r.fillable &&
        r.width >= MIN_HEIGHT &&
        r.height >= MIN_HEIGHT &&
        onSlide(r, slide) &&
        !occupied.some((o) => overlaps(r, o)),
    )
    .sort(
      (a, b) =>
        Number(b.fillKind === "content") - Number(a.fillKind === "content") ||
        b.width * b.height - a.width * a.height ||
        a.top - b.top ||
        a.left - b.left,
    )[0];
}

/** Fully on the slide: a layout placeholder far off it (hostile or broken) is not a place for a chart. */
const onSlide = (r: Rect, slide: { width: number; height: number }): boolean =>
  r.left >= 0 && r.top >= 0 && r.left + r.width <= slide.width && r.top + r.height <= slide.height;
