import { isPowerPointHost } from "../render/powerpoint";
import { t } from "./i18n";

/** The buttons that do nothing outside PowerPoint (a shared link opens the pane in a browser). */
const NEEDS_POWERPOINT = [
  "insert",
  "load-selection",
  "explode",
  "same-scale",
  "same-scale-sel",
  "json-insert-batch",
  "agenda-insert",
  "demo-insert",
  "harvey-insert",
  "check-insert",
  "flow-insert",
  "kpi-insert",
  "table-insert",
  "style-to-deck",
  "style-from-deck",
  "style-deck-theme",
];

/** Of those, the ones that are greyed out here as well, not only titled. */
const GREYED_OUTSIDE = ["style-to-deck", "style-from-deck", "style-deck-theme"];

/**
 * Give every button that needs PowerPoint its state for this host, together: greyed out where it is one of the deck-style ones, and
 * the one reason as its title (with the host there, its own title back). Called at boot, again when Office is ready (module scope runs
 * while `Office.context` is still undefined, so `isPowerPointHost()` answers false for every load inside PowerPoint and the
 * deck-style buttons stayed disabled for the whole session), and after every rebuild of the options panel, which makes
 * "Use deck theme" anew.
 */
export function syncHostOnlyButtons(): void {
  const host = isPowerPointHost();
  for (const id of NEEDS_POWERPOINT) {
    const el = document.getElementById(id) as HTMLButtonElement | null;
    if (!el) continue;
    if (GREYED_OUTSIDE.includes(id)) el.disabled = !host;
    el.dataset.ownTitle ??= el.title;
    el.title = host ? el.dataset.ownTitle : t("Needs PowerPoint: this pane is open in a browser.");
  }
}
