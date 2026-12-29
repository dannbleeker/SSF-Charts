import { decimalMark, spellNumber, splitValueList, typedNumber } from "./cell-number";
import type { ValueLine } from "./pane-state";

/**
 * Pure helpers for the "Value line" and numeric option boxes: how a typed list of values becomes lines (keeping the difference
 * arrow's anchor on the line it was drawn from), and how a list reads in a given locale. No DOM, no state.
 */

/**
 * The value lines the pane's two controls describe, in the order the chart arrived with, and where the difference arrow's anchor
 * lands in that list.
 *
 * Two controls, one ordered list with an index into it: the mean checkbox and the values box say nothing about order, but
 * `difference.fromValueLine` is a POSITION in the list they feed. Rebuilding the list mean-first on every keystroke would move the
 * anchor to another line (a chart `[{value: 100}, {mean}]` with `fromValueLine: 0` would start measuring from the mean).
 *
 * So the list is laid out on the SLOTS the chart came with: each loaded line is a slot, filled by the mean box (for the mean slot) or
 * by the next typed value (in the order typed), and typed values beyond the slots go on the end. A chart the pane built has no mean
 * slot until the box is ticked, and the mean goes first. The anchor follows its SLOT, not its index, so the same `loaded` and
 * `anchor` always come out right whatever the box said a moment ago: the line can be typed out and back in without losing the arrow.
 *
 * `anchor` is the index the chart LOADED with, into `loaded`. It comes back `undefined` while the line it names is not in the list,
 * rather than as an index that now names another line. `places` says the same of every loaded line, with -1 for one that is gone: the
 * nudges of their labels are numbered by place too.
 */
export function layOutValueLines(
  loaded: ValueLine[],
  wantMean: boolean,
  valuesText: string,
  anchor: number | undefined,
  locale = "en-US",
): { lines: ValueLine[]; anchor: number | undefined; places: number[] } {
  const values: number[] = [];
  // In the chart's locale (`splitValueList`, `typedNumber`): where the decimal is a comma, "1,5" is ONE line and entries are
  // separated by a semicolon. A dot-decimal locale keeps the comma list.
  for (const part of splitValueList(valuesText, locale)) {
    const v = typedNumber(part, locale);
    if (part.trim() && Number.isFinite(v)) values.push(v);
  }
  const slots: ValueLine["mode"][] = loaded.some((l) => l.mode === "mean") ? [] : ["mean"];
  // Two mean lines are one box: the second is the first for anchoring purposes.
  const slotOf = loaded.map((l) => {
    if (l.mode === "mean" && slots.includes("mean")) return slots.indexOf("mean");
    slots.push(l.mode);
    return slots.length - 1;
  });
  const lines: ValueLine[] = [];
  const at: number[] = [];
  let next = 0;
  for (const slot of slots) {
    const line: ValueLine | undefined =
      slot === "mean"
        ? wantMean
          ? { mode: "mean" }
          : undefined
        : next < values.length
          ? { mode: "value", value: values[next++] }
          : undefined;
    at.push(line ? lines.push(line) - 1 : -1);
  }
  while (next < values.length) lines.push({ mode: "value", value: values[next++] });
  const places = slotOf.map((slot) => at[slot] ?? -1);
  const landed = Number.isInteger(anchor) ? (places[anchor as number] ?? -1) : -1;
  return { lines, anchor: landed >= 0 ? landed : undefined, places };
}

/** What a Value-line box puts between entries, and in its hint: a semicolon where the locale's decimal is a comma. */
export function valueSeparator(locale: string): string {
  return decimalMark(locale) === "," ? "; " : ", ";
}

/**
 * The text of a Value-line box written in one locale, as the same entries written in another. Left as it is when any entry is not a
 * number: rewriting part of a list the user is still typing would destroy what they have.
 */
export function respellValueList(text: string, from: string, to: string): string {
  if (!text.trim()) return text;
  const numbers = splitValueList(text, from).map((part) => typedNumber(part, from));
  if (numbers.some((n) => !Number.isFinite(n))) return text;
  return numbers.map((n) => spellNumber(n, to)).join(valueSeparator(to));
}

/** The hint in an empty Value-line box: the list separator of the chart's locale. */
export function valueListHint(locale: string): string {
  return `e.g. 50${valueSeparator(locale)}100`;
}
