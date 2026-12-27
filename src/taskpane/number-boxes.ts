import { spellNumber, typedNumber } from "./cell-number";
import { optionsHost } from "./dom";
import { state } from "./pane-state";
import { renderPreview } from "./preview";
import { respellValueList, valueListHint } from "./value-lines";

/**
 * The options panel's numeric text boxes (axis scale, axis break, the value-line list): they show a number the way the label locale
 * spells it and store it the way the engine reads it, so a locale change has to respell what is on screen.
 */

/**
 * An Axis scale or Axis break box's STATE as the box writes it in the chart's locale ("1.5" -> "1,5" in da-DK). State keeps the
 * machine spelling (`boxValue`), and anything that is not a number is shown as it was typed.
 */
function boxText(stored: string): string {
  const n = Number(stored);
  return stored.trim() !== "" && Number.isFinite(n) ? spellNumber(n, state.locale) : stored;
}

/**
 * What an Axis scale or Axis break box puts in STATE: the number as typed, read in the chart's locale (`typedNumber`) and kept as
 * plain digits. Keeping the number, not the text, makes `currentConfig` independent of the locale (a stored "1.234" would silently
 * become 1234 when the locale changed). Text that is not a number is kept as typed, so `currentConfig` drops it and the box still
 * shows what was typed.
 */
function boxValue(typed: string): string {
  const n = typedNumber(typed, state.locale);
  return typed.trim() !== "" && Number.isFinite(n) ? String(n) : typed;
}

type NumberBoxKey = "scaleMin" | "scaleMax" | "breakFrom" | "breakTo";

/**
 * One label holding two text boxes that each take a number (Axis scale min and max, Axis break from and to), wired to the two
 * `state` fields `keys` name, with the label's words before the first box and between them. Each box carries its key
 * (`data-number-key`) so a change of locale can find it.
 */
export function numberPair(
  [before, between]: [string, string],
  placeholder: string,
  keys: [NumberBoxKey, NumberBoxKey],
): [HTMLLabelElement, HTMLInputElement, HTMLInputElement] {
  const label = document.createElement("label");
  label.className = "wide";
  const boxes = keys.map((key) => {
    const box = document.createElement("input");
    box.type = "text";
    box.style.width = "48px";
    box.placeholder = placeholder;
    box.value = boxText(state[key]);
    box.dataset.numberKey = key;
    return box;
  });
  const emit = () => {
    state[keys[0]] = boxValue(boxes[0].value);
    state[keys[1]] = boxValue(boxes[1].value);
    renderPreview();
  };
  boxes.forEach((box) => box.addEventListener("input", emit));
  label.append(before, boxes[0], between, boxes[1]);
  return [label, boxes[0], boxes[1]];
}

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

/**
 * The axis stops being logarithmic (its box, or the chart turned sideways): the foot Same scale gave the logarithmic axis goes
 * with it. Left in, a column chart began at 100 instead of zero. A minimum the user typed stays.
 */
export function dropLogFoot(): void {
  if (!(Number(state.scaleMin) > 0) || Number(state.scaleMin) !== state.scaleAutoMin) return;
  state.scaleMin = "";
  state.scaleAutoMin = undefined;
  refreshNumberBoxes(["scaleMin"]);
}

/**
 * The chart's locale just changed from `was`: write every number box in the new one. The state behind the four Axis boxes is plain
 * digits and does not move, only what the box SHOWS is spelled again ("1.234" is 1234 in one locale and 1.234 in the other). The
 * Value-line list has no state of its own, so it is read in the old locale and written in the new.
 */
export function respellNumberBoxes(was: string): void {
  refreshNumberBoxes();
  const list = optionsHost.querySelector<HTMLInputElement>("input[data-value-list]");
  if (!list) return;
  list.value = respellValueList(list.value, was, state.locale);
  list.placeholder = valueListHint(state.locale);
}
