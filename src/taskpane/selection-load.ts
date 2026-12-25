import { clipDeckText } from "../core/deck-text";
import { isChartKind } from "../core/samples";
import type { ChartConfig } from "../core/types";
import { loadChartFromSelection } from "../render/powerpoint";
import { SeveralChartsSelected } from "../render/several-charts";
import { applyConfig } from "./apply-config";
import { setSelectionBanner } from "./selection-banner";
import { currentConfig } from "./pane-state";
import { CHART_LOADED_MANUAL_NOTE, CHART_LOADED_NOTE, note } from "./status";
import { t } from "./i18n";

/**
 * "Edit selected chart": read the chart config off the selected shape's tag and
 * make it the chart the pane holds — plus the two small things Explode needs to
 * tell whether the pane changed while a write ran (`lastLoad`, `paneFingerprint`).
 */

/**
 * A tag the pane could not read, named for a person: by its title, else by
 * what the tag says it is (an agenda slide's from an old deck is
 * `kind "agenda"`), else as unreadable.
 */
export function tagName(cfg: unknown): string {
  const { title, kind } = (cfg && typeof cfg === "object" ? cfg : {}) as { title?: unknown; kind?: unknown };
  // The tag is the deck's text, of any length: clipped where it enters a note.
  if (typeof title === "string" && title.trim()) return clipDeckText(title.trim());
  return typeof kind === "string" ? `kind "${clipDeckText(kind)}"` : t("an unreadable chart");
}

/**
 * The one selected chart, for an action that works on one: null when the selection holds none, and `"several"` when it
 * holds more, with the note already written and nothing changed. Which of several charts is meant is not the pane's to guess.
 */
export async function oneSelectedChart(): Promise<Awaited<ReturnType<typeof loadChartFromSelection>> | "several"> {
  try {
    return await loadChartFromSelection();
  } catch (err) {
    if (!(err instanceof SeveralChartsSelected)) throw err;
    note("{n} charts are selected — select one chart and try again. Nothing was changed.", "err", { n: err.charts });
    return "several";
  }
}

const hasData = (cfg: unknown): boolean => !!(cfg as { data?: unknown } | null)?.data;

export async function doLoadSelection() {
  const found = await oneSelectedChart();
  if (found === "several") return;
  if (!found) {
    note("The selection is not an SSF chart — select an inserted chart group first.", "err");
    return;
  }
  // A TAG IS NOT ALWAYS A CHART. The skill tagged agenda slides until 84d5359,
  // and decks written before that still carry { kind: "agenda", chapters }:
  // this said "Chart loaded" and then failed with a raw TypeError out of
  // stateFromConfig. That throws before `state` is touched, so a refusal here
  // leaves the pane as it was. Named the way Same Scale names it.
  let cfg: unknown;
  let clipped: boolean;
  try {
    cfg = JSON.parse(found.configJson);
    // A kind this version lacks (a deck from a newer one) is refused whole, as every other way in refuses it: loaded, it was kept
    // as the kind but drawn as columns, and the next Update would have rewritten the slide's chart as something else.
    const kind = (cfg as { kind?: unknown } | null)?.kind;
    if (kind !== undefined && !isChartKind(kind)) {
      // No data: not a chart at all (an old agenda tag), said by the refusal below.
      if (!hasData(cfg)) throw new Error("not a chart");
      note(
        'This chart is of a type ("{kind}") this version of SSF Charts does not know, perhaps from a newer one. It was not opened and nothing was changed.',
        "err",
        { kind: clipDeckText(typeof kind === "string" ? kind : String(JSON.stringify(kind)), 40) },
      );
      return;
    }
    clipped = applyConfig(cfg as ChartConfig, found.target);
  } catch {
    note("This shape's SSF tag is not a chart this pane can open ({name}).", "err", { name: tagName(cfg) });
    return;
  }
  // The chart loads into the Chart tab: with Elements, Agenda or Automation open it is a hidden panel, and focus would go there.
  document.getElementById("tab-chart")?.click();
  lastLoad = { seq: lastLoad.seq + 1, fingerprint: paneFingerprint() };
  // "Edits will update it" is only so with Auto-update on; off, an edit changes the pane until Update chart is pressed.
  const autoUpdateOn = (document.getElementById("auto-update") as HTMLInputElement | null)?.checked;
  if (!clipped) note(autoUpdateOn ? CHART_LOADED_NOTE : CHART_LOADED_MANUAL_NOTE, "ok");
  // The banner offers to load the selected chart; once it is loaded the offer
  // is stale. Hiding it here rather than in the banner's own click handler
  // covers the other way in — the "Edit selected chart" button.
  setSelectionBanner(false);
}

/**
 * The last chart Edit selected chart loaded: a count, and the pane as the load
 * left it. Explode reads it to know the pane as it last agreed with a chart it
 * picked up mid-run (see `keepPaneThroughExplode`).
 */
export let lastLoad = { seq: 0, fingerprint: "" };

/**
 * The pane's chart as text, to ask whether it changed while a write ran. `render`
 * is left out: it is the one field Explode sets itself, so a pane that is
 * otherwise as it was still compares equal once it goes from picture to shapes.
 * Where the person may have changed it themselves, the caller compares it apart
 * (see `doExplode`).
 * A sheet `currentConfig` cannot read answers "" rather than throwing out of an
 * action that only wanted the comparison.
 */
export function paneFingerprint(): string {
  try {
    return JSON.stringify({ ...currentConfig(), render: undefined });
  } catch {
    return "";
  }
}
