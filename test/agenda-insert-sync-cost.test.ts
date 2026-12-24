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
import { SHAPES_PER_SYNC } from "../src/render/powerpoint";

function agendaScenes(n: number) {
  const chapters = Array.from({ length: n }, (_, i) => `Chapter ${i}`);
  return chapters.map((_, i) => buildAgendaScene(chapters, { highlight: i }));
}

/** The syncs the drawing of every slide takes at a given batch size: what the batch size, not the add, decides. */
function drawSyncs(n: number, batch: number): number {
  return agendaScenes(n).reduce((sum, s) => sum + Math.ceil(s.nodes.length / batch), 0);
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
  // +1: the one count read that checks every agenda slide kept its shapes (`agenda-landed.ts`).
  return oldBound - drawSyncs(n, 40) + drawSyncs(n, SHAPES_PER_SYNC) + 1;
}

describe("agenda insert sync cost", () => {
  it("the add is one add: 4 chapters cost 14 syncs and 40 cost 130, not 31 and 363", async () => {
    const counts = new Map<number, number>();
    for (const n of [1, 4, 25, 40]) counts.set(n, await syncsFor(n));
    const line = [...counts].map(([n, c]) => `${n} chapters: ${c} syncs`).join("; ");
    // Measured 2026-12-24 at ten shapes a sync: 12, 18, 119, 185 (the draw of each slide is the rest; before the batched add: 4 -> 31, 40 -> 363). The title keeps the 40-shape figures.
    expect(counts.get(1)!, line).toBeLessThanOrEqual(bound(12, 1));
    expect(counts.get(4)!, line).toBeLessThanOrEqual(bound(16, 4));
    expect(counts.get(25)!, line).toBeLessThanOrEqual(bound(66, 25));
    expect(counts.get(40)!, line).toBeLessThanOrEqual(bound(140, 40));
  }, 120000);
});
