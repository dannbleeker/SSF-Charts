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
  const n = Number(stored);
  return stored.trim() !== "" && Number.isFinite(n) ? spellNumber(n, state.locale) : stored;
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
 * Put the number boxes `keys` names (all four when it names none) back to what `state` holds, in place: nothing rebuilt, focus left
 * alone. A box that is written is written whole, so a caller names only the boxes whose state it changed ("5." half-typed would
 * read back as "5").
 */
export function refreshNumberBoxes(keys?: readonly NumberBoxKey[]): void {
  optionsHost.querySelectorAll<HTMLInputElement>("input[data-number-key]").forEach((box) => {
    const key = box.dataset.numberKey as NumberBoxKey;
    if (!keys || keys.includes(key)) box.value = boxText(state[key]);
  });
}
