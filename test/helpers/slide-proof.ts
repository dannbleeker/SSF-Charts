import { readAddedSlides } from "../../src/render/deck-reconcile";
import { DEMO_SLOT_TAG } from "../../src/render/chart-tags";
import type { SlideProof } from "../../src/render/slide-proof";
import type { FakeSlide } from "./office-host";

/**
 * The proof the repair pass would hold for the slide at `index`, taken from a real readback of it as it stands NOW.
 *
 * Stamps the slide with the slot tag and run of a claimed demo slide, then reads it back through
 * `readAddedSlides`, so the proof carries the slide's own id, slot, run and shape count and matches that slide and no other.
 * Call it AFTER the slide's shapes are built and BEFORE anything the test means to leave the writer unable to match.
 */
export async function proofOfSlide(deck: FakeSlide[], index = 0): Promise<SlideProof> {
  const slide = deck[index];
  slide.tags.add(DEMO_SLOT_TAG, JSON.stringify({ i: 0, title: "t", run: "r" }));
  const { snapshots } = await readAddedSlides(0, deck.length, false);
  const expect = snapshots.find((s) => s.index === index);
  if (!expect) throw new Error(`no readback of slide ${index}`);
  return { expect, counts: [expect.shapes] };
}
