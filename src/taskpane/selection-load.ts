import { isRecord } from "../core/config-parts";
import { clipDeckText } from "../core/deck-text";
import { isChartKind } from "../core/samples";
import type { ChartConfig } from "../core/types";
import { DECK_SCAN_CONFIG_BUDGET } from "../render/deck-scan";
import { loadChartFromSelection } from "../render/powerpoint";
import { ChartInUserGroup, SeveralChartsSelected } from "../render/several-charts";
import { applyConfig } from "./apply-config";
import { shapeRefusal } from "./config-check";
import { selectionIs } from "./selection-banner";
import { currentConfig } from "./pane-state";
import { inPlaceNote, note } from "./status";
import { t } from "./i18n";

/**
 * "Edit selected chart": read the chart config off the selected shape's tag and make it the chart the pane holds, plus the two small
 * things Explode needs to tell whether the pane changed while a write ran (`lastLoad`, `paneFingerprint`).
 */

/** A tag the pane could not read, named for a person: by its title, else by what the tag says it is (an old agenda slide's is `kind "agenda"`), else as unreadable. */
export function tagName(cfg: unknown): string {
  const { title, kind } = (cfg && typeof cfg === "object" ? cfg : {}) as { title?: unknown; kind?: unknown };
  // The tag is the deck's text, of any length: clipped where it enters a note.
  if (typeof title === "string" && title.trim()) return clipDeckText(title.trim());
  return typeof kind === "string" ? `kind "${clipDeckText(kind)}"` : t("an unreadable chart");
}

/** An action that works on one chart, pressed with several selected. */
export function saySeveralSelected(n: number): void {
  note("{n} charts are selected — select one chart and try again. Nothing was changed.", "err", { n });
}

/** An action that works on one chart, on a selection with a chart inside a group the person made. */
const sayChartInUserGroup = (): void =>
  note("The selected chart sits inside a group you made — ungroup it first, then select the chart.", "err");

/** One selected chart past the budget on its own: there is no smaller selection to make, so the read's own sentence. */
export const sayTooLargeToRead = (): void =>
  note(
    "The selected chart is too large to read: its settings and tags would pass {mb} MiB. Delete the chart and insert it again.",
    "err",
    { mb: DECK_SCAN_CONFIG_BUDGET / (1024 * 1024) },
  );

/** The note for a selection that was refused at the press, as the read at the action's turn would word it. */
export function sayRefusedSelection({
  charts,
  nested,
  overBudget,
}: {
  charts: number;
  nested: number;
  overBudget: number;
}) {
  const all = charts + nested + overBudget;
  if (all > 1) saySeveralSelected(all);
  else if (nested) sayChartInUserGroup();
  else if (overBudget === 1) sayTooLargeToRead();
  else if (overBudget)
    note("The selected charts are too large to read together — select one chart and try again.", "err");
}

/**
 * The one selected chart, for an action that works on one: null when the selection holds none, and `"several"` when it
 * holds more or a chart inside a group, with the note already written and nothing changed. Which of several charts is meant is not the pane's to guess.
 */
export async function oneSelectedChart(): Promise<Awaited<ReturnType<typeof loadChartFromSelection>> | "several"> {
  try {
    return await loadChartFromSelection();
  } catch (err) {
    if (err instanceof ChartInUserGroup) {
      sayChartInUserGroup();
      return "several";
    }
    if (!(err instanceof SeveralChartsSelected)) throw err;
    saySeveralSelected(err.charts);
    return "several";
  }
}

const notAChart = (cfg: unknown): void =>
  note("This shape's SSF tag is not a chart this pane can open ({name}).", "err", { name: tagName(cfg) });

/**
 * The chart in a selected shape's tag, or null with the note written: the one way in for "Edit selected chart" and for Explode, which
 * must refuse the same tags. A TAG IS NOT ALWAYS A CHART: decks written by older versions of the skill carry agenda tags
 * `{ kind: "agenda", chapters }`, and a file made by the skill may have a series without values.
 */
export function chartOfTag(configJson: string): ChartConfig | null {
  let cfg: unknown;
  try {
    cfg = JSON.parse(configJson);
  } catch {
    // not JSON: refused below, as unreadable
  }
  // A kind this version lacks (a deck from a newer one) is refused whole, as every other way in refuses it: loaded, it would be kept
  // as the kind but drawn as columns, and the next Update would rewrite the slide's chart as something else.
  const kind = isRecord(cfg) && cfg.data ? cfg.kind : undefined;
  if (kind !== undefined && !isChartKind(kind)) {
    note(
      'This chart is of a type ("{kind}") this version of SSF Charts does not know, perhaps from a newer one. It was not opened and nothing was changed.',
      "err",
      { kind: clipDeckText(typeof kind === "string" ? kind : String(JSON.stringify(kind)), 40) },
    );
    return null;
  }
  if (!shapeRefusal(cfg, cfg)) return cfg as ChartConfig;
  notAChart(cfg);
  return null;
}

export async function doLoadSelection() {
  const found = await oneSelectedChart();
  if (found === "several") return;
  if (!found) {
    note("The selection is not an SSF chart — select an inserted chart group first.", "err");
    return;
  }
  const cfg = chartOfTag(found.configJson);
  if (!cfg) return;
  let clipped: boolean;
  try {
    // The chart loads into the Chart tab: with Elements, Agenda or Automation open it is a hidden panel, and the focus that leaves the
    // banner with it has nowhere to go.
    document.getElementById("tab-chart")?.click();
    clipped = applyConfig(cfg, found.target);
  } catch {
    // `stateFromConfig` throws before `state` is touched, so the pane is as it was.
    notAChart(cfg);
    return;
  }
  lastLoad = { seq: lastLoad.seq + 1, fingerprint: paneFingerprint() };
  // "Edits will update it" is only so with Auto-update on: the note says the sentence that is true now.
  if (!clipped) note(inPlaceNote("loaded"), "ok");
  selectionIs(found.target);
}

/**
 * The last chart Edit selected chart loaded: a count, and the pane as the load left it. Explode reads it to know the pane as it last
 * agreed with a chart it picked up mid-run.
 */
export let lastLoad = { seq: 0, fingerprint: "" };

/**
 * The pane's chart as text, to ask whether it changed while a write ran. `render` is left out: it is the one field Explode sets
 * itself, so a pane otherwise unchanged still compares equal once it goes from picture to shapes (where the person may have changed
 * it, the caller compares it apart: `doExplode`). A sheet `currentConfig` cannot read answers "" rather than throwing out of an
 * action that only wanted the comparison.
 */
export function paneFingerprint(): string {
  try {
    return JSON.stringify({ ...currentConfig(), render: undefined });
  } catch {
    return "";
  }
}
