import { finiteNumber } from "../core/authored-number";
import { spellNumber, typedNumber } from "./cell-number";
import { optionsHost } from "./dom";
import { state } from "./pane-state";

/**
 * What the Axis scale and Axis break boxes show for a stored number and store for a typed one: the one way in and out of those four
 * boxes. A module of its own because `preview.ts` writes the boxes too, and the boxes themselves draw the preview.
 */

/**
 * An Axis scale or Axis break box's STATE as the box writes it in the chart's locale ("1.5" -> "1,5" in da-DK). State keeps the
 * machine spelling (`boxValue`), and anything that is not a number is shown as it was typed.
 */
export function boxText(stored: string): string {
  const n = finiteNumber(stored);
  return n !== undefined ? spellNumber(n, state.locale) : stored;
}

/**
 * What an Axis scale or Axis break box puts in STATE: the number as typed, read in the chart's locale (`typedNumber`) and kept as
 * plain digits. Keeping the number, not the text, makes `currentConfig` independent of the locale (a stored "1.234" would silently
 * become 1234 when the locale changed). Text that is not a number is kept as typed, so `currentConfig` drops it and the box still
 * shows what was typed.
 */
export function boxValue(typed: string): string {
  const n = typedNumber(typed, state.locale);
  return typed.trim() !== "" && Number.isFinite(n) ? String(n) : typed;
}

export type NumberBoxKey = "scaleMin" | "scaleMax" | "breakFrom" | "breakTo";

/**
 * A write to PowerPoint, or the pane itself, changed the value behind a box from `was` to `now` (both as the box shows them). A box
 * that shows anything else is being typed in ("6" on the way to 600, "5." to 5.5) and is left alone: what is typed next goes to the
 * state as ever, and a box left as it is shows the state again when it is done with (its `change`).
 */
export function writeBox(box: HTMLInputElement | null, was: string, now: string): void {
  if (box?.value === was) box.value = now;
}

/** The state behind the number boxes `was` names has changed from what it holds: show the new one, in place. */
export function refreshNumberBoxes(was: Partial<Record<NumberBoxKey, string>>): void {
  optionsHost.querySelectorAll<HTMLInputElement>("input[data-number-key]").forEach((box) => {
    const key = box.dataset.numberKey as NumberBoxKey;
    const old = was[key];
    if (old !== undefined) writeBox(box, boxText(old), boxText(state[key]));
  });
}
