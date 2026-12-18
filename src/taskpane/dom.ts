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
