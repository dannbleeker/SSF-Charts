/**
 * THE BLANK SLIDES THE ADD-IN ADDED TO LOOK AWAY FROM A ONE-SLIDE DECK AND COULD NOT TAKE BACK OUT.
 *
 * `withSlideDeselected` adds a temporary slide on a deck with nowhere else to look, parks the view on it, and deletes it when the
 * redraw is done. A delete that is not CONFIRMED (the host ignored it, or never answered) used to be a `console.warn`, so the user
 * never learned the deck had a blank slide more. It is recorded here, once per slide, and the pane's action guard says so in the
 * note of whatever action it was (Update, Explode, Same Scale, any other, on success and on failure alike), then clears it.
 *
 * Module state, for the reason `unnamedVerdict` is: one pane, one host, one operation at a time, read once by the caller that
 * posts the action's note and reset by taking it.
 */
let count = 0;
let allKnownLast = true;

/**
 * Record a scratch slide whose removal was not confirmed. `last` is whether the deck's own listing showed it as the LAST slide
 * (where the add puts it); anything less than that is not known, and the note then does not say where it is.
 */
export function noteStrayScratchSlide(last: boolean): void {
  count += 1;
  allKnownLast = allKnownLast && last;
}

/** The scratch slides left since the last take (how many, and whether every one is known to be the last slide), once. */
export function takeStrayScratchSlides(): { count: number; last: boolean } | undefined {
  if (!count) return undefined;
  const taken = { count, last: allKnownLast };
  count = 0;
  allKnownLast = true;
  return taken;
}
