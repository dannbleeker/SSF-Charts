/**
 * Where keyboard focus goes when the pane takes away the control that held it.
 *
 * A browser does not move focus when the focused element is hidden, replaced or
 * disabled: it falls to the page, and the next Tab starts from the top of the pane.
 * A mouse user never notices; a keyboard user has lost their place. Every place in
 * the pane that hides a container which can hold focus goes through here, so the
 * answer is one rule rather than a dozen:
 *
 *  - only when focus WAS inside what is being taken away (a person who has since
 *    moved to the datasheet keeps it there), and
 *  - to the first control in the list that a browser will give focus to NOW.
 */

/** Whether a browser would give `el` focus now: connected, not the page itself, not disabled, nothing above it hidden, closed or on a tab that is not showing. */
export function canTakeFocus(el: Element | null | undefined): el is HTMLElement {
  if (!(el instanceof HTMLElement) || !el.isConnected || el === document.body || el === document.documentElement)
    return false;
  if ((el as HTMLButtonElement).disabled) return false;
  for (let e: HTMLElement | null = el; e; e = e.parentElement) {
    if (e.hidden || e.style.display === "none" || e.inert) return false;
    // The other tabs' panels are hidden by the stylesheet (`.tab-panel` without `.active`), not by an attribute.
    if (e.classList.contains("tab-panel") && !e.classList.contains("active")) return false;
    const parent = e.parentElement;
    if (parent instanceof HTMLDetailsElement && !parent.open && e.tagName !== "SUMMARY") return false;
  }
  return true;
}

const FOCUSABLE = "a[href], button, input:not([type=hidden]), select, textarea, summary, [tabindex]";

/** Focus the first control that follows `after` in the page and is not inside it (a "skip" link's target); false when there is none. */
export function focusPast(after: Element): boolean {
  for (const el of document.querySelectorAll(FOCUSABLE)) {
    if (el === after || after.contains(el) || !(after.compareDocumentPosition(el) & Node.DOCUMENT_POSITION_FOLLOWING))
      continue;
    if ((el as HTMLElement).tabIndex < 0 || !canTakeFocus(el)) continue;
    el.focus();
    return true;
  }
  return false;
}

/** True when nothing holds focus: the page itself, or an element that can no longer take it. */
export function focusIsLost(): boolean {
  return !canTakeFocus(document.activeElement);
}

/**
 * Focus `el` and show it: the view stays where it is for a control already in it, and moves no further than it takes for one that is not.
 * A browser's own scroll may put the control anywhere, and with none the keyboard can stand on one nobody sees.
 */
export function focusInView(el: HTMLElement): void {
  el.focus({ preventScroll: true });
  el.scrollIntoView?.({ block: "nearest", inline: "nearest" });
}

/**
 * Give focus back to the first of `list` that can take it, and leave the view where it is: the person did not ask to go anywhere, and
 * may have scrolled off to read while the control was locked.
 */
export function giveFocusBack(list: ReadonlyArray<Element | null | undefined>): void {
  list.find(canTakeFocus)?.focus({ preventScroll: true });
}

/** Focus the first element of `list` that can take it, and show it; false when none can. */
export function focusFirstUsable(list: ReadonlyArray<Element | null | undefined>): boolean {
  for (const el of list) {
    if (canTakeFocus(el)) {
      focusInView(el);
      return true;
    }
  }
  return false;
}

/**
 * Run `change` (which hides, replaces or disables `host`), and if focus was inside `host` when it began, hand it to
 * the first usable element of `fallbacks`. Focus held anywhere else is left exactly where it is.
 */
export function keepFocusWhile(
  host: Element | null,
  change: () => void,
  fallbacks: ReadonlyArray<Element | null>,
): void {
  const had = !!host && host.contains(document.activeElement);
  change();
  if (had) focusFirstUsable(fallbacks);
}

/**
 * The control that last held focus, kept after the browser lets go of it (a button the pane disables loses focus
 * to the page, and the pane then cannot ask who had it). Updated on every focus move; null before the first.
 */
let lastFocused: HTMLElement | null = null;
if (typeof document !== "undefined") {
  document.addEventListener("focusin", (e) => {
    if (e.target instanceof HTMLElement) lastFocused = e.target;
  });
}

/** The element focus is on, or, when it has fallen to the page, the one it fell from. */
export function focusedOrLastFocused(): HTMLElement | null {
  return focusIsLost() ? lastFocused : (document.activeElement as HTMLElement);
}
