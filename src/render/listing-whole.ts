/**
 * Whether a listing of a slide's shapes is the WHOLE slide.
 *
 * A host that lists less than the slide holds (a short or empty read, `readsMissing`) hides shapes without an error. Two listings
 * compared (before and after a draw) then disagree about shapes the draw never touched, and an old shape looks new. The slide's
 * shape count rides the listing's own sync (`slideShapeIds`; no sync is added) and says here whether the listing matched it.
 * Kept beside the listing rather than in its type so that the many callers that want only the ids are unchanged.
 */
const wholeness = new WeakMap<Set<string>, boolean | undefined>();

/** Record what the count read in the listing's sync said: `total` is that count, or undefined when it never answered. */
export function noteListingWhole(ids: Set<string>, total: number | undefined): void {
  wholeness.set(ids, total === undefined ? undefined : total === ids.size);
}

/**
 * `true` when the listing matched the slide's count, `false` when it was proven short (or long), `"unproven"` when the count never
 * answered. A set that no listing recorded (a hand-built one) has no count to be judged by: `undefined`.
 */
export function listingWasWhole(ids: Set<string>): boolean | "unproven" | undefined {
  if (!wholeness.has(ids)) return undefined;
  return wholeness.get(ids) ?? "unproven";
}
