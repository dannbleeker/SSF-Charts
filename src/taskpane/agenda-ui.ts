/**
 * The agenda-chapters control and its live SVG preview. Like the element
 * widgets, this reads its own textarea and paints its own preview with no tie to
 * the chart-editing state — split out of app.ts to shrink the pane controller.
 * The actual "insert agenda slides" host action is in `element-inserts.ts` (it needs the
 * host renderer); `agendaChapters` is exported so that handler can reuse it.
 */
import { AGENDA_MAX_CHAPTERS, buildAgendaScene } from "../core/agenda";
import { sceneToSvg } from "../render/svg";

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

/** Repaint the agenda preview (the first chapter highlighted), or clear it. */
export function renderAgendaPreview(): void {
  const chapters = agendaChapters();
  const host = $("agenda-preview");
  host.innerHTML = chapters.length
    ? sceneToSvg(buildAgendaScene(chapters, { highlight: 0 }), { background: "#ffffff" })
    : "";
}

/** Wire the live preview to the chapters textarea and paint the initial state. */
export function wireAgendaPreview(): void {
  $("agenda-chapters").addEventListener("input", renderAgendaPreview);
  renderAgendaPreview();
}
