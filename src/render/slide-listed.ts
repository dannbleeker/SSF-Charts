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
 * on the deck, whatever its proxy said; a slide missing from a whole answer is gone; and no answer says neither, so the caller
 * must not call the slide gone. The look writes nothing.
 */
export async function slideIdsListed(
  context: PowerPoint.RequestContext,
  ids: readonly string[],
): Promise<Set<string> | undefined> {
  try {
    const slides = context.presentation.slides;
    slides.load("items/id");
    await boundedSync(context, "listing the deck's slides to check one the host would not resolve by id");
    const items = loadedItems(slides);
    if (!items) return undefined;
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
