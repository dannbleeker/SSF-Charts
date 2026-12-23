/**
 * A HELD ENTER OR SPACE PRESSES NOTHING A SECOND TIME.
 *
 * A key held down repeats its keydown. A browser clicks a focused button on every
 * repeated Enter, so a press that was meant once reached whatever took focus while
 * the key was still down: Enter held on Insert opened the slow-insert question,
 * focus moved into it, and the next repeat answered it, added slides and then pressed
 * Stop; held on ⋯ it pressed the menu's first item; held on "Save as template" the
 * name box took focus and the next repeat saved under the prefilled name.
 *
 * One capture-phase guard answers all of them, wherever focus is: a REPEATED Enter
 * or Space never activates a button, a link, a summary, a menu item or any other
 * pressable control, and a repeated Enter never answers a one-line box. What a held
 * key legitimately does is left alone: typing a character or a space in a box,
 * Backspace, arrows and Tab are never touched here; a repeated Enter in a textarea
 * makes new lines, and in the datasheet it walks down the column.
 *
 * THE KEYUP HALF. Space presses a control on KEY-UP, so a control that took focus
 * while the key was down (a question that opened under it) must not take the release
 * as a press it never saw begin. The first, non-repeated key-up of Enter or Space on
 * a pressable control whose key-down went to some other element is cancelled. A press
 * that began and ended on the same control is untouched.
 */

import { isImeKey } from "./ime-key";

/** The two keys that press a control; `e.key` spells Space as a space (older engines "Spacebar"). */
function pressKey(e: KeyboardEvent): "Enter" | " " | null {
  return e.key === "Enter" ? "Enter" : e.key === " " || e.key === "Spacebar" ? " " : null;
}

/** Controls a press on Enter or Space ACTIVATES. */
const PRESSABLE =
  'button, a[href], summary, select, [role="button"], [role="menuitem"], [role="tab"], [role="link"], [role="option"], ' +
  'input[type="button"], input[type="submit"], input[type="reset"], input[type="image"], input[type="checkbox"], input[type="radio"]';

/** Whether a press on `target` activates something: a button, link, summary, menu item, tab, checkbox, select. */
function pressable(target: EventTarget | null): boolean {
  return target instanceof Element && target.closest(PRESSABLE) !== null;
}

/** A one-line text box: Enter in it answers a question (saves, submits); Space in it types. */
function oneLineBox(target: EventTarget | null): boolean {
  return target instanceof HTMLInputElement && !pressable(target);
}

/** Whether a repeat of `key` on `target` must be cancelled. */
function refuses(target: EventTarget | null, key: "Enter" | " "): boolean {
  if (pressable(target)) return true;
  // A one-line box keeps typing spaces; only Enter answers it. The datasheet's cells use Enter to walk down.
  if (key === "Enter" && oneLineBox(target)) return !(target as HTMLElement).closest(".datasheet, #datasheet");
  return false;
}

/** Install the guard on `doc`; call once at boot, in the pane and in the Excel page. */
export function guardHeldKeys(doc: Document = document): void {
  /** Where each press key went DOWN, so its release can be told from one that began elsewhere. */
  const downOn = new Map<string, EventTarget | null>();
  doc.addEventListener(
    "keydown",
    (e) => {
      // A key that belongs to an input method is neither a press nor a repeat of one.
      if (isImeKey(e)) return;
      const key = pressKey(e);
      if (!key) return;
      if (!e.repeat) {
        downOn.set(key, e.target);
        return;
      }
      if (refuses(e.target, key)) {
        e.preventDefault();
        e.stopImmediatePropagation();
      }
    },
    true,
  );
  doc.addEventListener(
    "keyup",
    (e) => {
      const key = pressKey(e);
      if (!key) return;
      const began = downOn.get(key);
      downOn.delete(key);
      // The release of a press that began on another control (or before the pane saw it) presses nothing.
      if (began !== e.target && pressable(e.target)) {
        e.preventDefault();
        e.stopImmediatePropagation();
      }
    },
    true,
  );
  // A key released while the pane was not looking never sends its keyup here.
  doc.defaultView?.addEventListener("blur", () => downOn.clear());
}
