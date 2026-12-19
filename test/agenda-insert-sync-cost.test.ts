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

async function syncsFor(n: number): Promise<number> {
  const slides = [makeSlide("s1")];
  installHost(slides, []);
  const chapters = Array.from({ length: n }, (_, i) => `Chapter ${i}`);
  const scenes = chapters.map((_, i) => buildAgendaScene(chapters, { highlight: i }));
  const before = trips.syncs;
  await insertAgendaSlides(scenes);
  expect(slides.length).toBe(1 + n);
  return trips.syncs - before;
}

describe("agenda insert sync cost", () => {
  it("the add is one add: 4 chapters cost 14 syncs and 40 cost 130, not 31 and 363", async () => {
    const counts = new Map<number, number>();
    for (const n of [1, 4, 25, 40]) counts.set(n, await syncsFor(n));
    const line = [...counts].map(([n, c]) => `${n} chapters: ${c} syncs`).join("; ");
    // Measured with the fix: 11, 14, 60, 130 (the draw of each slide is the rest; before the batched add: 4 -> 31, 40 -> 363).
    expect(counts.get(1)!, line).toBeLessThanOrEqual(12);
    expect(counts.get(4)!, line).toBeLessThanOrEqual(16);
    expect(counts.get(25)!, line).toBeLessThanOrEqual(66);
    expect(counts.get(40)!, line).toBeLessThanOrEqual(140);
  }, 120000);
});
