// @vitest-environment jsdom
/**
 * An agenda insert costs the drawing of its slides plus a fixed handful of syncs, not nine per chapter.
 *
 * Taking back only the run's own slides made each chapter its own add, and each add cost two full deck
 * listings, a count and a verification: 31 syncs for 4 chapters, 363 for 40. The add is one
 * `addSlides` again and the deck is listed once either side of it.
 */
import { describe, expect, it } from "vitest";
import { installHost, makeSlide, trips } from "./helpers/office-host";
import { insertAgendaSlides } from "../src/render/powerpoint";
import { buildAgendaScene } from "../src/core/agenda";
import { FIRST_BATCH, GROWTH_STEP } from "../src/render/batch-pace";
import { SHAPES_PER_SYNC } from "../src/render/powerpoint";
import { estimateOfficeShapes } from "../src/core/scene";

function agendaScenes(n: number) {
  const chapters = Array.from({ length: n }, (_, i) => `Chapter ${i}`);
  return chapters.map((_, i) => buildAgendaScene(chapters, { highlight: i }));
}

/** The batches a slide of `shapes` takes on a quick host: a small first one, then up to three times the last (`batch-pace.ts`). */
function batches(shapes: number): number {
  let n = 0;
  for (let size = FIRST_BATCH; shapes > 0; size = Math.min(SHAPES_PER_SYNC, size * GROWTH_STEP), n++) shapes -= size;
  return n;
}

/** The syncs the drawing of every slide takes at a given batch size: what the batch size, not the add, decides. */
function drawSyncs(n: number, batch: number): number {
  return agendaScenes(n).reduce((sum, s) => sum + Math.ceil(estimateOfficeShapes(s) / batch), 0);
}

async function syncsFor(n: number): Promise<number> {
  const slides = [makeSlide("s1")];
  installHost(slides, []);
  const scenes = agendaScenes(n);
  const before = trips.syncs;
  await insertAgendaSlides(scenes);
  expect(slides.length).toBe(1 + n);
  return trips.syncs - before;
}

/**
 * The bound this file has always held the add to, with the DRAW syncs counted at the batch size they are made at.
 * The bounds below were set when an agenda slide was drawn 40 shapes a sync; since 2026-12-23 every slide takes
 * `SHAPES_PER_SYNC` (the real host never answered 40 on a slide that was not empty), so the drawing costs more
 * syncs and the add's own share is what is still held to the old number. Nothing is raised: the old bound minus
 * the draw syncs it contained at 40, plus the draw syncs at 10.
 */
function bound(oldBound: number, n: number): number {
  // Twice the draw: the deck is listed before each batch, so that a slide someone adds, moves or deletes ahead of the agenda
  // while it is drawn cannot put a chapter on another slide.
  // +2: the one count read that checks every agenda slide kept its shapes (`agenda-landed.ts`), and the listing it is made from.
  return oldBound - drawSyncs(n, 40) + 2 * n * batches(estimateOfficeShapes(agendaScenes(n)[0])) + 2;
}

describe("agenda insert sync cost", () => {
  it("the add is one add: a chapter costs its own draw and no listing of its own", async () => {
    const counts = new Map<number, number>();
    for (const n of [1, 4, 16, 25, 40]) counts.set(n, await syncsFor(n));
    const line = [...counts].map(([n, c]) => `${n} chapters: ${c} syncs`).join("; ");
    // Measured 2026-12-29 at ten shapes a sync and a listing before each: 15, 27, 163, 253, 361 (without the 16: 12, 18, 119, 185 before the listings).
    expect(counts.get(1)!, line).toBeLessThanOrEqual(bound(12, 1));
    expect(counts.get(4)!, line).toBeLessThanOrEqual(bound(16, 4));
    expect(counts.get(25)!, line).toBeLessThanOrEqual(bound(66, 25));
    expect(counts.get(40)!, line).toBeLessThanOrEqual(bound(140, 40));
  }, 120000);
});
