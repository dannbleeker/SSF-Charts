import type { EditTarget } from "./render-types";

/**
 * THE CONFIG A SCAN OR A SELECTION READ OFF A CHART, kept by the shape it came from.
 *
 * An update resolves its chart's shapes again, and when the host refuses that resolve (a by-id lookup refused,
 * the slide re-read from the collection) the config tag comes back as a proxy nobody loaded. The note then said
 * "the old chart's other shapes could not be counted" over a picture chart, which has none: the config WAS read, a
 * moment before, by the scan that made the target. Kept here so the count can use it. A bounded map keyed by slide
 * and shape id. A redraw gives a chart new ids; an update in place keeps them, so the config kept can be the one before it: good
 * enough for a count in a note, and used for nothing else.
 */
const MAX_KEPT = 64;
const kept = new Map<string, string>();

const keyOf = (slideId: string, shapeId: string) => `${slideId}|${shapeId}`;

/** Remember the config JSON a read found on the shape `shapeId` of `slideId`. */
export function rememberConfig(slideId: string, shapeId: string, configJson: string): void {
  const key = keyOf(slideId, shapeId);
  kept.delete(key);
  kept.set(key, configJson);
  if (kept.size > MAX_KEPT) kept.delete(kept.keys().next().value as string);
}

/** The config a read found on this target's anchor, when one did. */
export function priorConfigOf(target: Pick<EditTarget, "slideId" | "shapeId">): string | undefined {
  return kept.get(keyOf(target.slideId, target.shapeId));
}
