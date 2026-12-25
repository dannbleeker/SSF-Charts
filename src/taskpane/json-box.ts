import { $ } from "./dom";

/** The JSON box's text without a leading byte-order mark: a file saved by Notepad and pasted in carries one, and JSON.parse refuses it. */
export function readJsonBox(): string {
  return ($("json-io") as HTMLTextAreaElement).value.replace(/^\uFEFF/, "");
}

/**
 * Put `text` in the JSON box and take the person to it, selected. The box is on the Automation tab, so a button on another tab
 * that fills it has to open that tab, or what it says about the box points at something nobody can see.
 * Answers whether it replaced other text (an undo does not bring a programmatic value back, so the note says so).
 */
export function showInJsonBox(text: string): boolean {
  document.getElementById("tab-automation")?.click();
  const box = $("json-io") as HTMLTextAreaElement;
  const replaced = box.value.trim() !== "" && box.value !== text;
  box.value = text;
  box.focus();
  box.select();
  return replaced;
}
