/**
 * The pane's one DOM lookup: an element by id, typed by the caller.
 *
 * It does NOT check that the element exists. The pane's markup is fixed
 * (`taskpane.html`) and a missing id is a bug that should throw at the first
 * use, not be repaired here; the handful of lookups that tolerate absence
 * (`document.getElementById(...)` with a null check) say so at the call site.
 */
export const $ = <T extends HTMLElement>(id: string) => document.getElementById(id) as T;

/** The chart-type gallery, the live preview, and the options panel: the three hosts the pane redraws. */
export const gallery = $("gallery");
export const preview = $("preview");
export const optionsHost = $("options");

/**
 * Show or hide a live region (`role="status"`) whose text is already in the markup. Text that appears together WITH the
 * region is its initial content and is not announced (see `note()`), so on showing, the text is blanked, the region
 * revealed, and the text written back: a change to a rendered region. Hiding is a plain `display`.
 */
export function setLiveDisplay(el: HTMLElement, display: "" | "none"): void {
  const texts = display === "none" ? [] : [...el.childNodes].filter((n) => n.nodeType === 3 && n.textContent?.trim());
  const saved = texts.map((n) => n.textContent);
  for (const n of texts) n.textContent = "";
  el.style.display = display;
  texts.forEach((n, i) => (n.textContent = saved[i]));
}
