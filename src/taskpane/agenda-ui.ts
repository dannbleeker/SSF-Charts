/**
 * The agenda-chapters control and its live SVG preview. Like the element
 * widgets, this reads its own textarea and paints its own preview with no tie to
 * the chart-editing state — split out of app.ts to shrink the pane controller.
 * The actual "insert agenda slides" host action is in `element-inserts.ts` (it needs the
 * host renderer); `agendaChapters` is exported so that handler can reuse it.
 */
import { AGENDA_MAX_CHAPTERS, buildAgendaScene } from "../core/agenda";
import type { Scene } from "../core/scene";
import { sceneToSvg } from "../render/svg";
import { mergedStyle } from "./pane-state";

const $ = <T extends HTMLElement>(id: string) => document.getElementById(id) as T;

/** Every non-empty, trimmed line of the agenda textarea, uncapped. */
function agendaLines(): string[] {
  return ($("agenda-chapters") as HTMLTextAreaElement).value
    .split("\n")
    .map((l) => l.trim())
    .filter(Boolean);
}

/** The non-empty, trimmed chapter lines from the agenda textarea, at most `AGENDA_MAX_CHAPTERS`. */
export function agendaChapters(): string[] {
  return agendaLines().slice(0, AGENDA_MAX_CHAPTERS);
}

/** How many non-blank lines the agenda box holds past the cap (they are left out of the deck). */
export function agendaDroppedCount(): number {
  return Math.max(0, agendaLines().length - AGENDA_MAX_CHAPTERS);
}

/** The agenda slide for chapter `highlight`, in the colours the pane's charts are using (a chart on a dark deck is not drawn in black ink). `size` is the slide's; the preview is of a 16:9 one. */
export function agendaSlide(
  chapters: string[],
  highlight: number,
  size?: { width: number; height: number },
  style = mergedStyle(),
): Scene {
  return buildAgendaScene(chapters, { ...size, highlight, style });
}

/** Repaint the agenda preview (the first chapter highlighted), or clear it. */
export function renderAgendaPreview(): void {
  const chapters = agendaChapters();
  const host = $("agenda-preview");
  host.innerHTML = chapters.length
    ? sceneToSvg(agendaSlide(chapters, 0), { background: mergedStyle()?.background ?? "#ffffff" })
    : "";
}

/** Wire the live preview to the chapters textarea and paint the initial state. */
export function wireAgendaPreview(): void {
  $("agenda-chapters").addEventListener("input", renderAgendaPreview);
  // A style is imported or loaded on other tabs: the preview is repainted when one is opened, by a click or by the arrow keys,
  // which move the focus.
  document.querySelectorAll(".tabs .tab").forEach((tab) => {
    for (const event of ["click", "focus"]) tab.addEventListener(event, renderAgendaPreview);
  });
  renderAgendaPreview();
}
