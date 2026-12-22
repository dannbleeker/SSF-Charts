/**
 * The one shape the pane last drew and remembered by name.
 */
import { trace } from "../core/trace";
import { VISIBLE_SLIDE_KEY } from "./run-state";
import { listChartsInDeck, scanGap, scanIsComplete } from "./deck-scan";

/** Where an existing SSF chart lives on the deck, for in-place update. */
/**
 * A shape this host has demonstrably consented to name, for the one probe that
 * cannot manufacture one.
 *
 * `shape-resolve-held-slide-proxy` asks whether a SHAPE can be resolved by id
 * through a slide handle a sync old. It has answered `no-scratch-shape` in **216
 * of 216 rounds** and never once reached its question, because it needs an id
 * for a shape it just created and this host will not give one: it refuses to
 * name a shape in the batch that made it, and `shape-proxy-survives-one-sync`
 * answers `unreadable` for reading the proxy back a sync later. Both doors shut.
 *
 * The probe's own comment named the way out and it has sat there unbuilt:
 *
 * > It becomes askable the moment anything on this host consents to name a
 * > shape: an id from a chart the self-test has already drawn and tagged would
 * > do, since those shapes demonstrably carry ids the host honours.
 *
 * This is that. One id, from the last chart whose config tag actually WROTE —
 * the write is the proof the host honours the id, which is why a chart that lost
 * its config is not recorded.
 *
 * NOT A CACHE and never read as one. It is a single sample handed to a
 * diagnostic; nothing in the drawing or update paths reads it. It is deliberately
 * NOT cleared between rounds either: a stale id makes the probe answer
 * `unreadable` or throw, which is a real answer about an aged handle, where
 * having nothing makes it answer nothing at all.
 */
let lastNamedShape: { slideId: string; shapeId: string } | null = null;

export function rememberNamedShape(slideId: string, shapeId: string): void {
  // NOT "(visible)". `slideKeyFor` returns that when the host would not name the
  // slide, and it is the one string that looks like a slide key and cannot be
  // resolved as one — handing it to `slides.getItemOrNullObject` yields a null
  // object, which the probe would report as a slide that never resolved. A
  // diagnostic must not be fed a value it will misread.
  if (!slideId || !shapeId || slideId === VISIBLE_SLIDE_KEY) return;
  lastNamedShape = { slideId, shapeId };
}

/**
 * Forget a shape that has just been deleted.
 *
 * The record exists to hand the probe an id THIS HOST HAS AGREED TO NAME, and a
 * deleted shape's id is no longer one — the host answers "no such shape on that
 * slide", which is indistinguishable from it refusing a lookup for a shape that
 * is present. Rounds 242 and 243 read `unreadable` for exactly this reason and
 * looked, twice, like office-js #2903 confirmed.
 *
 * Silent when the id is not the one held: the caller deletes shapes constantly
 * and only one of them is ever the recorded one.
 */
export function forgetNamedShape(ids: readonly string[]): void {
  if (lastNamedShape && ids.includes(lastNamedShape.shapeId)) lastNamedShape = null;
}

/** The last shape this host named, or null before any chart has been tagged. */
export function namedShape(): { slideId: string; shapeId: string } | null {
  return lastNamedShape;
}

/**
 * Take the named id from a chart the deck HAS, right now.
 *
 * Remembering was the wrong mechanism and four rounds paid for it. A record
 * written when a chart is tagged is only as good as the minutes that follow, and
 * a round spends those minutes redrawing, replacing and sweeping. Round 247
 * settled it: the recorded pair came from chart 7/8, four further updates ran
 * after it, and the id was NOT among the eleven shapes its slide actually held.
 * The probe then reported `unreadable` — which reads as office-js #2903 and was
 * nothing of the kind.
 *
 * A scan is an OBSERVATION rather than a memory: every pair it returns was just
 * enumerated off a slide, so the shape existed a second ago rather than at some
 * point earlier in the round. That is the property the probe needs and the one
 * `rememberNamedShape` could not promise.
 *
 * Clears the record when the deck holds no charts at all. There is then nothing
 * this host has agreed to name, and saying so costs the probe one honest
 * deferral — where keeping a stale id costs a confident wrong answer.
 *
 * A failed scan leaves the record alone: it has said nothing about the deck, and
 * discarding evidence on no evidence is its own mistake.
 *
 * "FAILED" INCLUDES A SCAN THAT RETURNED. `listChartsInDeck` does not throw when
 * pages will not read — it counts them into `unread` and hands back whatever
 * charts it did find, which on a deck whose every page failed is none. That is
 * the same empty array as a deck with no charts, and this function used to read
 * it as one (`unread=8 slides=8` is an ordinary answer on this host). Only a
 * COMPLETE scan may conclude the deck holds no chart; see `scanIsComplete`,
 * whose rule is that every caller drawing a conclusion from what a scan did not
 * contain asks first. A throw from the slide count already left the record
 * alone, in `harness-ui.ts`'s catch, so the two kinds of failed scan now agree.
 */
export async function refreshNamedShapeFromDeck(): Promise<{ slideId: string; shapeId: string } | null> {
  const scan = await listChartsInDeck();
  const found = scan.charts.find((c) => c.target.slideId && c.target.shapeId && c.target.slideId !== VISIBLE_SLIDE_KEY);
  if (found) rememberNamedShape(found.target.slideId, found.target.shapeId);
  else if (scanIsComplete(scan)) lastNamedShape = null;
  else
    trace("probe", "the deck scan could not see the whole deck — keeping the recorded chart", {
      gap: scanGap(scan),
      kept: lastNamedShape !== null,
    });
  return lastNamedShape;
}

/** Test seam — a suite must not inherit an id from the test before it. */
export function _resetNamedShapeForTest(): void {
  lastNamedShape = null;
}

/**
 * Test seam for the empty-id guard, which the fake cannot reach.
 *
 * This host has been seen to decline to name a shape, and an empty id handed to
 * the probe is worse than none: `getItemOrNullObject("")` throws or answers
 * nothing, so the probe reports `threw` or `unreadable` — a real-looking answer
 * about a bogus input. The fake always supplies proper ids, so the guard is
 * unreachable through `insertSceneIntoSlide` and needs its own door.
 */
export function _rememberNamedShapeForTest(slideId: string, shapeId: string): void {
  rememberNamedShape(slideId, shapeId);
}
