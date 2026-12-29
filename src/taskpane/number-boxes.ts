import { optionsHost } from "./dom";
import { state } from "./pane-state";
import { boxText, boxValue, refreshNumberBoxes, type NumberBoxKey } from "./number-box-values";
import { renderPreview } from "./preview";
import { respellValueList, valueListHint } from "./value-lines";

/**
 * The options panel's numeric text boxes (axis scale, axis break, the value-line list): they show a number the way the label locale
 * spells it and store it the way the engine reads it, so a locale change has to respell what is on screen.
 */

/**
 * One control with its words in a label of its own, for a row that holds several: a label round all of them would hand a click
 * on any of its words to the first control.
 */
export function ownLabel(...parts: (string | Node)[]): HTMLLabelElement {
  const label = document.createElement("label");
  label.append(...parts);
  return label;
}

/**
 * One row holding two text boxes that each take a number (Axis scale min and max, Axis break from and to), wired to the two
 * `state` fields `keys` name, with the label's words before the first box and between them. Each box carries its key
 * (`data-number-key`) so a change of locale can find it.
 */
export function numberPair(
  [before, between]: [string, string],
  placeholder: string,
  keys: [NumberBoxKey, NumberBoxKey],
): [HTMLDivElement, HTMLInputElement, HTMLInputElement] {
  const row = document.createElement("div");
  row.className = "wide";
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
  boxes.forEach((box, i) => {
    box.addEventListener("input", emit);
    box.addEventListener("change", () => (box.value = boxText(state[keys[i]])));
  });
  row.append(ownLabel(before, boxes[0]), " ", ownLabel(between.trimStart(), boxes[1]));
  return [row, boxes[0], boxes[1]];
}

/**
 * The axis stops being logarithmic (its box, or the chart turned sideways): the foot Same scale gave the logarithmic axis goes
 * with it. Left in, a column chart began at 100 instead of zero. A minimum the user typed stays.
 */
export function dropLogFoot(): void {
  if (!(Number(state.scaleMin) > 0) || Number(state.scaleMin) !== state.scaleAutoMin) return;
  const { scaleMin } = state;
  state.scaleMin = "";
  state.scaleAutoMin = undefined;
  refreshNumberBoxes({ scaleMin });
}

/**
 * The chart's locale just changed from `was`: write every number box in the new one. The state behind the four Axis boxes is plain
 * digits and does not move, only what the box SHOWS is spelled again ("1.234" is 1234 in one locale and 1.234 in the other). The
 * Value-line list has no state of its own, so it is read in the old locale and written in the new.
 */
export function respellNumberBoxes(was: string): void {
  optionsHost
    .querySelectorAll<HTMLInputElement>("input[data-number-key]")
    .forEach((box) => (box.value = boxText(state[box.dataset.numberKey as NumberBoxKey])));
  const list = optionsHost.querySelector<HTMLInputElement>("input[data-value-list]");
  if (!list) return;
  list.value = respellValueList(list.value, was, state.locale);
  list.placeholder = valueListHint(state.locale);
}
