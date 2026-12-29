/**
 * THE SLIDE ADDED FOR A CHART, waited for, and taken back out when the draw onto it fails.
 *
 * Real PowerPoint for the web, 2026-12-23 (docs/evidence/live-2026-12-23.md, section i1): "put it on a slide of its own" added the slide
 * (`landed: 1`), the next listing of the deck did not hold it yet, and the pane drew on the slide the user was looking at instead, which is
 * another slide than the one they chose. The draw then timed out and the added slide stayed in the deck, empty, and nothing said so.
 *
 * Three rules, all of them about the slide this action added (its id came out of `addSlideForChart` a moment ago):
 *   - a slide the listing does not hold yet is waited for (re-listed every half second for up to six), because the listing lags the add;
 *   - a chart that still goes on another slide is SAID to have gone there, with the added slide's state, in the note of the Insert;
 *   - a draw that fails on the added slide takes that slide back out when it is proved ours (by id, in the listing) and EMPTY (a fresh
 *     count of exactly 0); otherwise the note says an empty slide was added, or that the added slide holds shapes, and which.
 * Nothing here deletes a slide it has not proved: a slide that will not list, count or delete is left and named.
 */
import { READBACK_TIMEOUT_MS } from "./host-timing";
import { boundedSync } from "./host-deadline";
import { errorText } from "./office-error-text";
import { trace } from "../core/trace";
import { loadedItems, loadedValue } from "./office-proxy-read";
import { countSlideShapesOnce, deleteSlideById, slideIds } from "./deck-slides";
import { throwIfStopped } from "./run-stop";
import type { SlideThunk } from "./render-types";

/** How long a slide the add reported is waited for before the draw goes elsewhere, and how often the deck is asked. */
const ADDED_SLIDE_WAIT_MS = 6000;
const LIST_EVERY_MS = 500;

const pause = (ms: number) => new Promise<void>((resolve) => setTimeout(resolve, ms));

/** The deck's slide ids, asked again once when the first read fails: one refused sync is a bad moment, not an answer. */
export async function listDeckTwice(): Promise<string[] | undefined> {
  return (await slideIds().catch(() => undefined)) ?? (await slideIds().catch(() => undefined));
}

/**
 * The deck's slide ids after an add: the listing can lag the slides it added, so it is asked until `added` more than `before` are in it, or
 * the wait is up. EVERY add an action makes lists the deck through here. A Stop does not end the wait: a slide the listing does not hold
 * yet cannot be told from someone else's, nor taken back out.
 */
export async function listAfterAdd(before: string[] | undefined, added: number): Promise<string[] | undefined> {
  const known = new Set(before);
  const until = Date.now() + ADDED_SLIDE_WAIT_MS;
  for (;;) {
    const ids = await listDeckTwice();
    if (!before || !ids || ids.filter((id) => !known.has(id)).length >= added) return ids;
    if (Date.now() + LIST_EVERY_MS > until) return ids;
    await pause(LIST_EVERY_MS);
  }
}

/**
 * The deck's listing, asked IN THE CALLER'S OWN CONTEXT (a draw's), until it holds `slideId`, for up to `waitMs`. The index is where it sits,
 * -1 when it does not, and `notInTheDeck` is true only when the deck ANSWERED, every id in the answer was readable, and the id is not among
 * them (an unanswered or unreadable listing is not an absent slide).
 */
export async function listUntilHeld(
  context: PowerPoint.RequestContext,
  slideId: string,
  waitMs = ADDED_SLIDE_WAIT_MS,
): Promise<{ index: number; notInTheDeck: boolean; ids: (string | undefined)[] }> {
  const until = Date.now() + waitMs;
  const all = context.presentation.slides;
  for (;;) {
    all.load("items/id");
    await boundedSync(context, "looking for the added slide", READBACK_TIMEOUT_MS);
    const ids = loadedItems(all)?.map((s) => loadedValue(() => s.id));
    const index = ids?.indexOf(slideId) ?? -1;
    const notInTheDeck = !!ids && index < 0 && ids.every((id) => typeof id === "string" && !!id);
    if (!notInTheDeck || Date.now() + LIST_EVERY_MS > until) return { index, notInTheDeck, ids: ids ?? [] };
    throwIfStopped();
    await pause(LIST_EVERY_MS);
  }
}

/**
 * The thunk for the slide `slideId`, found at `index` of the listing `known`: addressed by its position (see `insertSceneIntoSlide`
 * for why not by its id), and found again by its id in a fresh listing each time `prove` is called. A slide listed under a new name at the
 * same place, in a deck that has as many slides as before, is the one the host renamed: `slideName` says the new name, and so does
 * `listedNameOf` to the caller, who holds the old one. Any other listing without it says the slide is gone, and the draw ends with `ownSlideVanished`.
 * `prove` asks in the draw's own context unless it is handed another way to ask, which a draw that timed out needs.
 * A listing that is refused, half answered or never answered says nothing about the slide, and is not the caller's step failing.
 */
export function followSlide(
  context: PowerPoint.RequestContext,
  slideId: string,
  index: number,
  known: readonly (string | undefined)[],
): SlideThunk {
  let id = slideId;
  let at = index;
  const prove = async (listing = () => deckListing(context)) => {
    const ids = await listing().catch((err: unknown) => {
      trace("insert", "the deck would not list its slides between two steps of a draw", { error: errorText(err) });
      return undefined;
    });
    if (!ids?.length || !ids.every((x) => typeof x === "string" && !!x)) return;
    const now = ids.indexOf(id);
    if (now >= 0) {
      if (now !== at) trace("insert", "the chart's slide has moved in the deck", { slideId: id, from: at, to: now });
      at = now;
    } else if (known.length === ids.length && !known.includes(ids[at])) {
      trace("insert", "the chart's slide is listed under a new name", { from: id, to: ids[at], index: at });
      id = ids[at] as string;
      renamed = { from: slideId, to: id };
    } else {
      throw Object.assign(new Error("the slide the chart was being drawn on is no longer in the deck"), {
        ownSlideVanished: true,
      });
    }
    known = ids;
  };
  return Object.assign(() => context.presentation.slides.getItemAt(at), { prove, slideName: () => id });
}

/** The last slide a draw followed to a new name, for the caller that added it and knows it by the old one. */
let renamed: { from: string; to: string } | undefined;

const listedNameOf = (slideId: string): string => (renamed?.from === slideId ? renamed.to : slideId);

/** The ids of the deck's slides in order, asked in the caller's own context; undefined for no list, and for an id nobody could read. */
async function deckListing(context: PowerPoint.RequestContext): Promise<(string | undefined)[] | undefined> {
  const all = context.presentation.slides;
  all.load("items/id");
  await boundedSync(context, "checking the slide", READBACK_TIMEOUT_MS);
  return loadedItems(all)?.map((s) => loadedValue(() => s.id));
}

/** What became of the slide added for a chart that went elsewhere, or whose draw failed. */
export type OwnSlideFate = "removed" | "empty" | "holds-shapes" | "unknown";

/**
 * Take the added slide back out when it is proved ours and empty. `removed`: it was in the deck, held no shape (a fresh count of 0), and
 * its delete was confirmed, or a fresh listing no longer holds it. `empty`: proved empty, and a fresh listing still holds it. `holds-shapes`: it holds something,
 * and is left. `unknown`: the deck would not say.
 */
export async function takeBackAddedSlide(addedSlideId: string): Promise<OwnSlideFate> {
  const slideId = listedNameOf(addedSlideId);
  try {
    const ids = await slideIds().catch(() => undefined);
    if (!ids || !ids.includes(slideId)) return "unknown";
    const n = (await countSlideShapesOnce([slideId])).get(slideId);
    if (n === undefined) return "unknown";
    if (n !== 0) return "holds-shapes";
    if (await deleteSlideById(slideId)) return "removed";
    // "Not confirmed" is not "still there": the delete may have landed on a sync that never answered. It was listed a moment ago.
    const now = await slideIds().catch(() => undefined);
    return !now ? "unknown" : now.includes(slideId) ? "empty" : "removed";
  } catch {
    trace("insert", "taking back the slide added for a chart failed", { slideId });
    return "unknown";
  }
}

/**
 * The slide the user chose was not in the deck, so the chart was drawn on the selected slide. Module state, taken once by the pane,
 * which says so beside the Insert's own outcome (one pane, one host, one operation at a time).
 */
let wentElsewhere: string | undefined;

export function noteChartWentToTheSelectedSlide(chosenSlideId: string): void {
  wentElsewhere = chosenSlideId;
}

export function takeChartWentToTheSelectedSlide(): string | undefined {
  const taken = wentElsewhere;
  wentElsewhere = undefined;
  return taken;
}
