/**
 * Whether a key event belongs to an input method (Japanese, Chinese, Korean), not to the page.
 *
 * During a composition, Enter commits the text, Escape cancels it and the arrows pick a candidate. A browser says so
 * as `isComposing`, or, where the composition has already ended by the time keydown fires (Safari, the Enter that
 * confirms a conversion), as keyCode 229. A handler that answers Enter or Escape returns on this first, and leaves the
 * event alone so the input method still gets it.
 */
export function isImeKey(e: KeyboardEvent): boolean {
  return e.isComposing || e.keyCode === 229;
}

/** Whether an arrow, Home or End is held with Alt, Ctrl or Meta: the browser's or the host's to answer, not the page's. */
export function isModified(e: KeyboardEvent): boolean {
  return e.altKey || e.ctrlKey || e.metaKey;
}
