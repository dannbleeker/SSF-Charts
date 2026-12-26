import { isImeKey } from "./ime-key";
import type { SheetModel } from "./sheet-model";
import { mountDatasheet } from "./datasheet";
import { focusPast } from "./focus";
import { seriesNamesOf } from "./sheet-model";
import { $ } from "./dom";
import {
  followsPoints,
  indexFieldsOf,
  hasOpeningMark,
  isShiftable,
  redoStructureStep,
  restoreIndexFields,
  rolesDiffer,
  restoreOpeningMark,
  shiftIndexFields,
  undoStructureStep,
} from "./index-shift";
import {
  endColourPick,
  endTyping,
  noteStructure,
  redoStep,
  snapshot,
  undoStep,
  type HeldChart,
  type HistoryMove,
} from "./history";
import { renderOptions, syncDataGatedControls } from "./options-panel";
import { renderPreview, renderPreviewForEdit, syncSeriesSwatches } from "./preview";
import { state, type AppState } from "./pane-state";
import { note, noteUntilEdit } from "./status";
import { transposeSideChannels } from "./transpose-meta";

/**
 * The datasheet as the pane wires it: the grid's mount, the positional
 * side-channels its structure edits must move, and Ctrl+Z / Ctrl+Y over the
 * history in `history.ts`.
 */

/** The mounted grid; assigned once, by `wireDatasheet`, before anything else in the pane can reach it. */
let sheetApi: { setSheet(next: SheetModel): void };

/** A row or column edit moved an index field; its `onChange` follows, and the panel has to be told. */
let fieldsMoved = false;

/** Puts a whole chart back into the pane; registered by apply-config (which imports this module, not the reverse). */
let chartRestorer: ((chart: HeldChart) => void) | undefined;
/** Reads the chart the pane holds now, so an undo or redo can keep it for the way back. */
let chartHolder: (() => HeldChart | null) | undefined;
export function onRestoreChart(fn: (chart: HeldChart) => void, hold?: () => HeldChart | null): void {
  chartRestorer = fn;
  chartHolder = hold;
}

/**
 * How many categories and series a grid holds: a row, column or transpose edit changes it. Counted from the grid
 * (the header's columns, and the rows `sheetToData` turns into series: `seriesNamesOf` skips them the same way),
 * never by evaluating it: `sheetToData` parses every cell and runs every formula, and an undo paid for two of
 * those (5 s on a 20,000-cell sheet of chained formulas) to compare two counts.
 */
export function dataShape(cells: string[][]): string {
  return `${Math.max(0, (cells[0]?.length ?? 0) - 1)}x${seriesNamesOf({ cells }).length}`;
}

function restore(move: HistoryMove, direction: "undo" | "redo") {
  if (move.chart && chartRestorer) {
    endColourPick();
    chartRestorer(move.chart);
    return;
  }
  const { cells, seriesColors, seriesMeta, idx } = JSON.parse(move.snap) as {
    cells: string[][];
    idx?: unknown;
    seriesColors: AppState["seriesColors"];
    seriesMeta: AppState["seriesMeta"];
  };
  endColourPick();
  // A step that changed the grid's SHAPE was a row or column edit, which moved the
  // index fields with it (`shiftIndexFields`); undoing it has to move them back.
  // A same-shape step is a typed value, and must not overwrite a CAGR arrow or an
  // explode list the user set in the panel since.
  const old = state.sheet.cells;
  const step = move.step;
  // A transpose of a square sheet keeps the shape and is a structure edit all the same.
  const reshaped =
    cells.length !== old.length ||
    (cells[0]?.length ?? 0) !== (old[0]?.length ?? 0) ||
    !!step?.changes.some((c) => c.kind === "reset");
  const before = JSON.stringify(indexFieldsOf(state));
  const shapeBefore = dataShape(old);
  if (step && isShiftable(step.changes)) {
    // Move the fields as they are NOW by the inverse (or the repeat) of the edit; the
    // snapshot's copy predates whatever the panel did after it. Not gated on the grid's
    // shape: a keystroke that blanks a series' last cell removes the series (the row
    // stays, as a separator) and drops its fill and variance, with the shape unchanged.
    if (direction === "undo") undoStructureStep(step.changes, step.pre, step.post);
    else redoStructureStep(step.changes);
    // A transpose has no inverse to move them by: undone, they are what they were at the press, not at the last snapshot.
  } else if (reshaped) restoreIndexFields(direction === "undo" && step ? step.pre : idx);
  else restoreOpeningMark(idx);
  state.sheet = { cells };
  state.seriesColors = seriesColors;
  state.seriesMeta = seriesMeta;
  sheetApi.setSheet(state.sheet);
  // The swatches show the colours that were just put back — and the series: an
  // undone pick left its colour on the swatch while the chart beside it had gone
  // back, and an undone "+ Row" left a picker for a series that no longer exists.
  syncSeriesSwatches();
  // The arrow's from/to boxes, the exploded-slice list: they were filled when the panel was
  // built and do not know the fields moved. Rebuilt only when they did, so a plain row edit
  // leaves the colour pickers (and whoever has focus in them) alone.
  // Also when the number of categories or series differs: the panel's ranges (an arrow's "to" box,
  // the exploded-slice list, per-series pickers) were built for the OLD count, and an index field
  // that happens not to move (a column inserted past the arrow) leaves them stale otherwise.
  if (JSON.stringify(indexFieldsOf(state)) !== before || dataShape(cells) !== shapeBefore) renderOptions();
  renderPreview();
}

/** Input types with no text of their own to undo — Ctrl+Z over them means the pane's undo. */
const NON_TEXT_INPUTS = new Set([
  ...["checkbox", "radio", "range", "button", "submit", "reset", "color", "file", "image", "hidden"],
  ...["date", "datetime-local", "month", "time", "week"],
]);

/**
 * Whether Ctrl+Z / Ctrl+Y landed in a text box that has an undo of its own.
 *
 * The listener below sits on `document` and answered every Ctrl+Z in the pane: in
 * the Agenda box, the JSON box, the chart title, the template name, a KPI or flow
 * field it reverted the DATASHEET by a step and cancelled the keystroke, so the
 * text the user was typing was not undone and their data changed on a tab they
 * were not looking at. With "Auto-update chart" on, `restore` ends in
 * `renderPreview` and the reverted data reached the slide too. Redo did the same.
 *
 * Only a text box is exempt. The grid's own cells are not: their edits ARE the
 * pane's history (`snapshot` runs on every `input`), so the grid keeps the pane's
 * undo and a native one there would fight it. And everywhere the page has no text
 * to undo — a checkbox, a select, a button, the page itself — the shortcut still
 * means "undo the last datasheet edit", which is what the README promises.
 */
function ownsTextUndo(target: EventTarget | null): boolean {
  if (!(target instanceof HTMLElement) || target.closest("#datasheet")) return false;
  if (target.isContentEditable || target instanceof HTMLTextAreaElement) return true;
  return target instanceof HTMLInputElement && !NON_TEXT_INPUTS.has(target.type);
}

/**
 * Whether the Chart tab is the one showing. The datasheet lives on it and nowhere else, so
 * Ctrl+Z / Ctrl+Y over a button or a select on Elements, Agenda or Automation must not reach it:
 * it reverted data the user could not see (and, with auto-update on, the slide). A page with no
 * tab bar has no other tab to be on.
 */
function chartTabActive(): boolean {
  const tab = document.querySelector<HTMLElement>('.tabs .tab[data-tab="chart"]');
  return !tab || tab.classList.contains("active");
}

/** Put a snapshot's sheet back into the grid and the pane. */
export function setSheet(next: SheetModel): void {
  sheetApi.setSheet(next);
}

/**
 * Register Ctrl+Z / Ctrl+Y, mount the grid onto `#datasheet`, and take the
 * baseline snapshot the first undo returns to. Called once, at boot.
 */
export function wireDatasheet(): void {
  document.addEventListener("keydown", (e) => {
    if (!(e.ctrlKey || e.metaKey) || isImeKey(e) || ownsTextUndo(e.target) || !chartTabActive()) return;
    // Lower-cased, because Caps Lock reports Ctrl+Z as "Z"; and Ctrl+Shift+Z is
    // the other standard redo, so Shift decides which way "z" goes.
    const key = e.key.toLowerCase();
    if (key === "z" && !e.shiftKey) {
      const move = undoStep(chartHolder);
      if (move === undefined) return;
      e.preventDefault();
      restore(move, "undo");
    } else if (key === "y" || (key === "z" && e.shiftKey)) {
      const move = redoStep(chartHolder);
      if (move === undefined) return;
      e.preventDefault();
      restore(move, "redo");
    }
  });

  // Leaving a cell ends its typing step; so does the focus going to the options or anywhere else in the pane.
  $("datasheet").addEventListener("focusout", endTyping);
  // Every cell is a Tab stop, as in PowerPoint's own tables: a way past the grid for the keyboard, shown only while it has focus.
  $("skip-datasheet").addEventListener("click", () =>
    focusPast($("datasheet").querySelector(".sheet-scroll") ?? $("datasheet")),
  );

  sheetApi = mountDatasheet(
    $("datasheet"),
    state.sheet,
    (sheet, typed) => {
      state.sheet = sheet;
      snapshot(typed && `${typed.row},${typed.col}`);
      // After the structure handler below, which the grid calls first: the pickers
      // are positional, and the series colours they show have just been moved.
      syncSeriesSwatches();
      // A row or column edit moved an index field (CAGR arrow, explode list); the panel's
      // boxes still show where it was, and an edit to one end would write the other back.
      if (fieldsMoved) renderOptions();
      fieldsMoved = false;
      renderPreviewForEdit();
      syncDataGatedControls();
    },
    // seriesColors / seriesMeta are POSITIONAL, so a row or column the grid
    // splices in or out has to move them too — otherwise every series below the
    // edit inherits its neighbour's colour and combo type, and a routine
    // datasheet edit silently changes what the chart draws.
    (change) => {
      // A list or nothing: see `stateFromConfig`. One bad field must not abort a
      // grid edit half-way.
      // A rename that changed no role is not a structure edit: most keystrokes in a series name.
      if (change.kind === "series-roles" && !rolesDiffer(state.kind, change.was, change.names)) return;
      // A paste of another table matters to an opening total alone.
      if (change.kind === "replace" && !hasOpeningMark(state)) return;
      // Which columns are points matters to the nudges numbered among them; a chart with none keeps its undo steps whole.
      if (change.kind === "points" && !followsPoints(state)) return;
      // Said to the history first: it keeps the fields as they stand, for the undo.
      noteStructure(change);
      // A transpose drops the mark (the swapped sheet has no opening total) and parks it for the way back.
      const opening = hasOpeningMark(state);
      const before = JSON.stringify(indexFieldsOf(state));
      shiftIndexFields(change);
      if (JSON.stringify(indexFieldsOf(state)) !== before) fieldsMoved = true;
      // The "to category" boxes of an arrow that is not ticked are built from the category count,
      // which these changes move even when no index field does.
      if (change.kind === "category-insert" || change.kind === "category-remove" || change.kind === "reset")
        fieldsMoved = true;
      const listsOf = (m: AppState["seriesMeta"][number]) =>
        [m?.colors, m?.days, m?.carry].filter((l) => Array.isArray(l)) as (string | number | null)[][];
      switch (change.kind) {
        case "series-insert":
          state.seriesColors.splice(change.index, 0, undefined);
          state.seriesMeta.splice(change.index, 0, undefined);
          break;
        case "series-remove":
          state.seriesColors.splice(change.index, 1);
          state.seriesMeta.splice(change.index, 1);
          break;
        case "category-insert":
        case "category-remove":
          // Per-point colours are indexed by CATEGORY, so they follow the column.
          for (const m of state.seriesMeta) {
            for (const list of listsOf(m)) {
              if (change.kind === "category-insert") list.splice(change.index, 0, null);
              else list.splice(change.index, 1);
            }
          }
          break;
        case "reset": {
          // A transpose turns series into categories: the per-cell lists swap with the
          // cells, and the per-series ones are parked for the way back.
          const next = transposeSideChannels(
            state.seriesColors,
            state.seriesMeta,
            change.series ?? state.seriesMeta.length,
            change.categories ?? 0,
            change.from && change.to ? { from: change.from, to: change.to } : undefined,
            opening,
          );
          state.seriesColors = next.seriesColors;
          state.seriesMeta = next.seriesMeta;
          if (next.opening) restoreOpeningMark({ totalIndices: [0] });
          break;
        }
      }
    },
    // The sheet's own voice — today only the European-paste reading, which
    // rewrites the user's cells and therefore has to say so.
    //
    // "none", not "ok" and not "busy". Not "ok" because a green tick over a
    // reinterpretation of the user's numbers reads as confirmation rather than as
    // the flag it is. Not "busy" either, which was the first choice here and was
    // picked for its colour without reading what it DOES: "busy" un-hides the
    // progress bar and skips the settled count, so the pane would have implied
    // work in flight for a paste that had already finished. A neutral hint says
    // the one true thing — this happened, look at it — and claims nothing else.
    (message, params, untilEdit) => (untilEdit ? noteUntilEdit : note)(message, "none", params),
    () => followsPoints(state),
    () => state.kind === "waterfall",
  );

  snapshot();
}
