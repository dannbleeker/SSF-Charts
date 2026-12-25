import { $ } from "./dom";
import { dropNote, noteUntilEdit } from "./status";

/** The JSON box's text without a leading byte-order mark: a file saved by Notepad and pasted in carries one, and JSON.parse refuses it. */
export function readJsonBox(): string {
  return ($("json-io") as HTMLTextAreaElement).value.replace(/^\uFEFF/, "");
}

/** The last text the pane itself put in the JSON box: replacing it is not replacing the person's own text. */
let lastPut = "";

/** The note that describes what the box holds now ("the link is selected", "style exported"): any rewrite of the box ends it. */
let aboutBox = "";

/** Say that `text` (a note just posted, English source) describes the box's content, so the next rewrite of the box takes it away. */
export function noteAboutBox(text: string): void {
  aboutBox = text;
}

/**
 * A note about what the box holds that also ends at the next edit: an import refusal says "that text is not a chart", so it is not
 * true once Export has put the current chart there, nor once the person types (`wireJsonBoxInput`).
 */
export function noteAboutBoxUntilEdit(
  text: string,
  status: "ok" | "err" | "none",
  params?: Record<string, string | number>,
): void {
  noteUntilEdit(text, status, params);
  noteAboutBox(text);
}

/** Typing in the box ends the note about what it held before: "Invalid JSON" is stale the moment the person starts correcting it. */
export function wireJsonBoxInput(): void {
  $("json-io").addEventListener("input", () => {
    if (aboutBox) dropNote(aboutBox);
    aboutBox = "";
  });
}

/** Put `text` in the JSON box; answers whether it replaced text of the person's (not blank, not an earlier export or link of ours). */
export function putInJsonBox(text: string): boolean {
  const box = $("json-io") as HTMLTextAreaElement;
  if (aboutBox) dropNote(aboutBox);
  aboutBox = "";
  const replaced = box.value.trim() !== "" && box.value !== text && box.value !== lastPut;
  box.value = text;
  lastPut = text;
  return replaced;
}

/**
 * Put `text` in the JSON box and take the person to it, selected. The box is on the Automation tab, so a button on another tab
 * that fills it has to open that tab, or what it says about the box points at something nobody can see.
 * Answers whether it replaced other text (an undo does not bring a programmatic value back, so the note says so).
 */
export function showInJsonBox(text: string): boolean {
  document.getElementById("tab-automation")?.click();
  const box = $("json-io") as HTMLTextAreaElement;
  const replaced = putInJsonBox(text);
  box.focus();
  box.select();
  return replaced;
}
