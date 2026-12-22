/**
 * Whether the deck's own slide list names a slide the host would not resolve by id.
 */
import { trace } from "../core/trace";
import { boundedSync } from "./host-deadline";
import { errorText } from "./office-error-text";
import { loadedItems, loadedValue } from "./office-proxy-read";

/**
 * Of these slide ids, the ones the deck's slide list names, or undefined when the list was not read.
 *
 * `slides.getItemOrNullObject(id)` answering null is not proof the slide is gone. The host's resolution of a slide added in
 * this session comes and goes (CLAUDE.md, the 2026-08-12 rounds: "the host's ability to resolve a freshly added slide's id comes
 * and goes within a single run"), and it has been measured answering null for a slide that `slides.load("items/id")` lists in
 * the same minute. A caller that read the null as "deleted" told the person a chart that was on the slide was no longer there.
 *
 * This is asked ONLY after a null answer, so a run in which every slide resolves pays nothing for it. A slide in the answer is
 * on the deck, whatever its proxy said; a slide missing from a WHOLE answer is gone; and no answer says neither, so the caller
 * must not call the slide gone. The look writes nothing.
 *
 * Whole is checked, not assumed: the deck's own slide count is queued in the same sync, and a list with fewer slides than the
 * count (or a count the host did not answer) is not a whole one, so a slide missing from it is not shown to be gone. This
 * is the shape `listSlideToSettle` and the deck scan already corroborate a shape list by.
 */
export async function slideIdsListed(
  context: PowerPoint.RequestContext,
  ids: readonly string[],
): Promise<Set<string> | undefined> {
  try {
    const slides = context.presentation.slides;
    slides.load("items/id");
    let count: { value: number } | undefined;
    try {
      count = slides.getCount();
    } catch {
      count = undefined;
    }
    await boundedSync(context, "listing the deck's slides to check one the host would not resolve by id");
    const items = loadedItems(slides);
    if (!items) return undefined;
    const total = loadedValue(() => count?.value);
    if (typeof total !== "number" || items.length < total) {
      trace(
        "update",
        "the deck's slide list is not shown to be whole, so a slide missing from it is not shown to be gone",
        {
          listed: items.length,
          count: total ?? null,
        },
      );
      return undefined;
    }
    const listed = items.map((s) => loadedValue(() => s.id));
    // A listing with an id it would not give is not a whole one, and a slide missing from it is not shown to be gone.
    if (!listed.every((id): id is string => typeof id === "string" && !!id)) return undefined;
    const have = new Set(listed);
    return new Set(ids.filter((id) => have.has(id)));
  } catch (err) {
    trace("update", "could not list the deck's slides to check one the host would not resolve", {
      error: errorText(err),
    });
    return undefined;
  }
}
