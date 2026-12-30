import { pushAll } from "../core/agg";
import { watchChosenCell } from "./chosen-cell";
import { isImeKey } from "./ime-key";
import { MAX_CATEGORIES, MAX_SERIES } from "../core/chart";
import { hasStandIn, readBreaks, showBreaks, wireBreakCopy } from "./line-breaks";
import { pluralKey, t } from "./i18n";
import { tableTextFromHtml } from "./clipboard-html";
import {
  blockNote,
  countedCategories,
  countedRowsAndColumns,
  fitBlockToBudget,
  growNote,
  cellBudget,
  sheetWindow,
  windowNote,
  windowRefusal,
  type SheetNote,
} from "./sheet-budget";
import { fromEuropeanNumber, looksEuropean, typedDecimal } from "./cell-number";
import { isPlainCell, MAX_SHEET_COLS, MAX_SHEET_ROWS, parseClipboardBlock } from "./clipboard-grid";
import { lastColumnOf } from "./sheet-formula";
import { shiftFormulas } from "./sheet-formula-shift";
import type { SheetModel, SheetStructureChange } from "./sheet-model";
import {
  editCell,
  insertColumn,
  countLostReferences,
  countNoNumberFormulas,
  countTextCells,
  TEXT_CELLS_MANY,
  TEXT_CELLS_ONE,
  insertSeriesRow,
  removeColumn,
  removeRow,
  reportingPointFlips,
  reportRowFlips,
  seriesNamesOf,
  seriesRows,
  transposeAndReport,
} from "./sheet-model";

/**
 * The parsed block cut to what fits from the cell it lands on, and whether anything was left out.
 *
 * Only what would extend the sheet past what a chart holds is cut: a sheet may already be longer than `MAX_SHEET_ROWS`
 * (a transposed one has a row per category), and a block that lands inside what is there adds no cells, so the sheet's
 * own size raises the limit. Then the cell budget (`MAX_SHEET_CELLS`) applies; `budget` says it was what cut the block.
 */
function fitBlock(
  parsed: { grid: string[][]; cut: boolean },
  ri: number,
  ci: number,
  cells: string[][],
): { grid: string[][]; cut: boolean; budget: boolean } {
  const rows = Math.max(0, Math.max(MAX_SHEET_ROWS, cells.length) - ri);
  const cols = Math.max(0, Math.max(MAX_SHEET_COLS, lastColumnOf(cells) + 1) - ci);
  const capped = parsed.grid.slice(0, rows).map((r) => (r.length > cols ? r.slice(0, cols) : r));
  const grid = fitBlockToBudget(capped, ri, ci, cells);
  const shorter = (a: string[][], b: string[][]) => a.length < b.length || a.some((r, i) => r.length < b[i].length);
  const budget = shorter(grid, capped);
  return { grid, cut: parsed.cut || budget || shorter(capped, parsed.grid), budget };
}

/** The note for a transpose that would pass what a chart holds, or null when it fits. */
function transposeOverflow(cells: string[][]): [string, Record<string, number | string>] | null {
  const width = cells.reduce((w, r) => Math.max(w, r.length), 0);
  const series = Math.max(0, width - 1);
  const categories = Math.max(0, cells.length - 1);
  // The swap keeps the cell count, so it passes the budget only if the sheet already did; said anyway, as growNote does.
  if (series <= MAX_SERIES && categories <= MAX_CATEGORIES && cells.length * width <= cellBudget()) return null;
  return [
    "Transpose would make {series} series and {categories}; a chart holds at most {maxSeries} series and {maxCategories} categories. Nothing was changed.",
    { series, categories: countedCategories(categories), maxSeries: MAX_SERIES, maxCategories: MAX_CATEGORIES },
  ];
}

/** The note for a block that was cut: an EN catalogue key and its parameters. */
function cutNote(grid: string[][]): SheetNote {
  return [
    "Pasted the first {rows} and {cols}; a chart holds at most {series} series and {categories}.",
    {
      ...countedRowsAndColumns(
        grid.length,
        grid.reduce((w, r) => Math.max(w, r.length), 0),
      ),
      series: MAX_SERIES,
      categories: countedCategories(MAX_CATEGORIES),
    },
  ];
}

/** What the pane says when a paste carries HTML with no table in it and no plain text. */
const NO_TABLE_NOTE =
  "Nothing was pasted — the clipboard holds no text and no table the sheet can read. Copy the cells again, or paste them as plain text.";

/**
 * The text of a paste: the clipboard's plain text, or when it has none and carries HTML, the text of that HTML's first
 * table. `null` when the paste is answered here: HTML with no table pastes nothing and says so.
 */
function pastedText(e: ClipboardEvent, onNote: (message: string) => void): string | null {
  const text = e.clipboardData?.getData("text/plain") ?? "";
  const html = text === "" ? (e.clipboardData?.getData("text/html") ?? "") : "";
  if (!html) return text;
  const fromTable = tableTextFromHtml(html);
  if (fromTable === null) {
    e.preventDefault();
    onNote(NO_TABLE_NOTE);
  }
  return fromTable;
}

/** What the pane says when it rewrites cells out of the European convention: after a paste, and after a typed cell. */
const EUROPEAN_NOTE_ONE =
  "Read as European numbers — 1.234 as 1234, 987,5 as 987.5. Rewrote 1 cell; edit it if it is wrong.";
const EUROPEAN_NOTE_MANY =
  "Read as European numbers — 1.234 as 1234, 987,5 as 987.5. Rewrote {n} cells; edit any that are wrong.";
/** The note for `n` rewritten cells, as the `[message, params]` an `onNote` takes. */
const europeanNote = (n: number): [string, { n: number }] => [
  pluralKey(n, EUROPEAN_NOTE_ONE, EUROPEAN_NOTE_MANY),
  { n },
];

const NO_NUMBER_NOTE_ONE =
  "1 formula gave no number, so its cell counts as empty. Formulas can use + - * / % ( ), SUM, AVERAGE, MIN and MAX, with commas between arguments (not ;) and a point as the decimal sign (1.05, not 1,05).";
const NO_NUMBER_NOTE_MANY =
  "{n} formulas gave no number, so their cells count as empty. Formulas can use + - * / % ( ), SUM, AVERAGE, MIN and MAX, with commas between arguments (not ;) and a point as the decimal sign (1.05, not 1,05).";
/** The note for `n` formulas that gave no number, as the `[message, params]` an `onNote` takes. */
const noNumberNote = (n: number): [string, { n: number }] => [
  pluralKey(n, NO_NUMBER_NOTE_ONE, NO_NUMBER_NOTE_MANY),
  { n },
];

/**
 * What a paste says, as one note: the note line holds one note and a later one replaces an earlier, so notes said one
 * after another would hide each other. Said in the order given: data left out first.
 */
function sayAll(
  onNote: (message: string, params?: Record<string, string | number>, untilEdit?: boolean) => void,
  notes: SheetNote[],
  untilEdit = false,
): void {
  if (notes.length === 1) onNote(...notes[0], untilEdit);
  else if (notes.length) onNote(notes.map(([message, params]) => t(message, params)).join(" "), undefined, untilEdit);
}

/** What the sheet keeps of a cell's typed text: its decimal-comma reading where there is one, else the text as it is. */
function keptText(text: string, ri: number, ci: number): string {
  return typedDecimal(text, ri, ci) ?? text;
}

/** Wire the leaving of a data cell to `typedDecimal`: the cell shows the number as read, and the pane says so. */
function wireTypedDecimal(
  input: HTMLInputElement,
  ri: number,
  ci: number,
  cells: () => string[][],
  waterfall: () => boolean,
  changed: () => void,
  said: (message: string, params?: Record<string, string | number>, untilEdit?: boolean) => void,
): void {
  input.addEventListener("change", () => {
    const out = typedDecimal(readBreaks(input.value), ri, ci);
    if (out === null) {
      // Said on leaving the cell, not on each keystroke.
      for (const note of gapNotes(cells(), [[""]], ri, ci, waterfall())) said(...note, true);
      return;
    }
    // Chromium also says "change" for a box it removes while being rebuilt: after an undo or a paste the box is stale.
    if (cells()[ri]?.[ci] !== out) return;
    input.value = showBreaks(out);
    changed();
    said(...europeanNote(1));
  });
}

/** What the cells of `grid`, landed at (`ri`, `ci`), leave as gaps in the chart: asked of a typed cell, a pasted one and a pasted block alike. */
function gapNotes(cells: string[][], grid: string[][], ri: number, ci: number, waterfall: boolean): SheetNote[] {
  const notes: SheetNote[] = [];
  // A formula that gives no number is a gap, and a pasted block can hold many: said once.
  const wide = grid.reduce((w, r) => Math.max(w, r.length), 0);
  const noNumber = countNoNumberFormulas(cells, ri, ci, grid.length, wide);
  if (noNumber) notes.push(noNumberNote(noNumber));
  // So is a value cell that holds text: said as the Excel page says it (`sheet-model.ts`), after the other notes.
  const textCells = countTextCells(cells, grid, ri, ci, waterfall);
  if (textCells) notes.push([pluralKey(textCells, TEXT_CELLS_ONE, TEXT_CELLS_MANY), { n: textCells }]);
  return notes;
}

/**
 * Text with a real "↵" or word joiner, pasted into one cell: the box would read it back as a line break, so it goes in
 * as the box shows it, at the caret and over the selection, through the box's own input listener (one edit, one undo step).
 */
function insertShown(box: HTMLInputElement, text: string): void {
  box.setRangeText(showBreaks(text), box.selectionStart ?? 0, box.selectionEnd ?? 0, "end");
  box.dispatchEvent(new InputEvent("input", { bubbles: true, inputType: "insertFromPaste" }));
}

/**
 * The pasted block with the cells that land on a label blanked: row 0 is the category names and column 0 the series
 * names, and a name is text. "0,5" as a bin label must not be rewritten to "0.5", and labels are not evidence about
 * how the numbers beside them are written, so they stay out of that vote too.
 */
function dataCells(grid: string[][], ri: number, ci: number): string[][] {
  return grid.map((row, dr) => row.map((v, dc) => (ri + dr === 0 || ci + dc === 0 ? "" : v)));
}

/** Write a pasted block into the sheet at (`ri`, `ci`), growing it to fit; returns how many cells were rewritten out of the European convention. */
function pasteGrid(cells: string[][], grid: string[][], ri: number, ci: number): number {
  // Decided once for the whole block, the only place the evidence exists: a single "1.234" cannot say whether it is a
  // thousand or a fraction, a paste that also carries "987,5" can (`looksEuropean`).
  const european = looksEuropean(dataCells(grid, ri, ci));
  let converted = 0;
  const grewFrom = cells.length;
  // The sheet grows once, before anything is written: every row padded to the widest column the block writes, then the
  // rows it runs past the end appended. Padding per pasted cell cost cells times rows. The end state is the one the
  // per-cell loop reached, which fix-p3-datasheet.test.ts keeps as the definition.
  let lastRow = -1;
  let width = 0;
  grid.forEach((row, dr) =>
    row.forEach((_, dc) => {
      lastRow = Math.max(lastRow, ri + dr);
      width = Math.max(width, ci + dc + 1);
    }),
  );
  if (lastRow >= 0) {
    for (const mr of cells) while (mr.length < width) mr.push("");
    while (cells.length <= lastRow) cells.push(cells[0].map(() => ""));
  }
  grid.forEach((row, dr) => {
    row.forEach((val, dc) => {
      const r = ri + dr;
      const c = ci + dc;
      // Rewritten into the grid, so the reading is visible and correctable (`fromEuropeanNumber`); `converted`
      // counts only cells that actually changed.
      const stored = european && r > 0 && c > 0 ? fromEuropeanNumber(val) : val;
      if (stored !== val) converted++;
      cells[r][c] = stored;
    });
  });
  // A row this paste appended and left fully blank is `sheetToData`'s stack separator, so a pasted column with a gap
  // past the end of the sheet would split one stacked column into two sub-stacks. "+ Row" is guarded against creating
  // exactly this row. Seeded rather than dropped: the blank row keeps every later value on the category it was pasted
  // against, and a row with a name and no numbers is an empty series, which is what the user pasted.
  const used = new Set(cells.map((r) => (r[0] ?? "").trim()));
  for (let r = grewFrom; r < cells.length; r++) {
    if (cells[r].some((v) => v.trim() !== "")) continue;
    let n = r;
    while (used.has(`Series ${n}`)) n++;
    used.add(`Series ${n}`);
    cells[r][0] = `Series ${n}`;
  }
  return converted;
}

/**
 * Every cell says where it is, for a screen reader: the inputs have no label, `<th>` or caption. Named from the
 * sheet's own headers ("Enterprise, 2024"); the header cells name themselves by axis, since their own text is already
 * the label. Asked again on every render and on every keystroke in a header cell (`relabelUnder`), because typing a
 * header never rebuilds the grid.
 */
function cellName(cells: string[][], ri: number, ci: number): string {
  const rowName = cells[ri]?.[0]?.trim();
  const colName = cells[0]?.[ci]?.trim();
  return ri === 0 && ci === 0
    ? "Corner cell: paste a whole table with its headings here"
    : ri === 0
      ? `Column ${ci} heading`
      : ci === 0
        ? `Row ${ri} heading`
        : `${rowName || `Row ${ri}`}, ${colName || `column ${ci}`}`;
}

/** A header cell was typed in: the data cells in its row (or column) are named from it. */
function relabelUnder(host: HTMLElement, cells: string[][], ri: number, ci: number): void {
  const under = ci === 0 ? `input[data-row="${ri}"]` : `input[data-col="${ci}"]`;
  host.querySelectorAll<HTMLInputElement>(under).forEach((el) => {
    el.setAttribute("aria-label", cellName(cells, Number(el.dataset.row), Number(el.dataset.col)));
  });
}

function focusCell(host: HTMLElement, row: number, col: number) {
  const el = host.querySelector<HTMLInputElement>(`input[data-row="${row}"][data-col="${col}"]`);
  if (el) {
    el.focus();
    el.select();
  }
}

/** Excel-style navigation: Enter ↓, Shift+Enter ↑, arrows move at the text boundaries. */
function handleNav(
  host: HTMLElement,
  shown: { rows: number; cols: number },
  e: KeyboardEvent,
  ri: number,
  ci: number,
  input: HTMLInputElement,
) {
  // A key that belongs to an IME is not navigation: during a composition Enter commits the text and the arrows pick a
  // candidate, reported as `isComposing` or as keyCode 229 once composition has ended by the time keydown fires.
  if (isImeKey(e)) return;
  // Ctrl, Alt or Meta with a key, and Shift with an arrow (a selection), are the input's own.
  if (e.ctrlKey || e.altKey || e.metaKey || (e.shiftKey && e.key !== "Enter")) return;
  const atStart = input.selectionStart === 0 && input.selectionEnd === 0;
  const atEnd = input.selectionStart === input.value.length && input.selectionEnd === input.value.length;
  const move = (r: number, c: number) => {
    e.preventDefault();
    focusCell(host, r, c);
  };
  if (e.key === "Enter" && e.shiftKey) {
    // As in Excel, Shift+Enter goes up.
    if (ri > 0) move(ri - 1, ci);
  } else if (e.key === "Enter" || e.key === "ArrowDown") {
    if (ri < shown.rows - 1) move(ri + 1, ci);
  } else if (e.key === "ArrowUp") {
    if (ri > 0) move(ri - 1, ci);
  } else if (e.key === "ArrowRight" && atEnd) {
    if (ci < shown.cols - 1) move(ri, ci + 1);
  } else if (e.key === "ArrowLeft" && atStart) {
    if (ci > 0) move(ri, ci - 1);
  }
}

/**
 * "− Row" / "− Column" at the cursor: the cursor to keep, or null when nothing went. Removing the last row or column
 * leaves the cursor on the last one left. With no cursor it says what to do.
 */
function removeAtCursor(
  cells: string[][],
  cursor: { row: number; col: number } | null,
  axis: "row" | "col",
  onStructure: (change: SheetStructureChange) => void,
  onNote: (message: string) => void,
): { row: number; col: number } | null {
  if (!cursor) {
    onNote(axis === "row" ? "Click a cell in the row to remove first." : "Click a cell in the column to remove first.");
    return null;
  }
  const done =
    axis === "row" ? removeRow(cells, cursor.row, onStructure) : removeColumn(cells, cursor.col, onStructure);
  if (!done) {
    // Either the cursor is in the header row or series-name column, or the sheet is at its minimum.
    const header = axis === "row" ? cursor.row <= 0 : cursor.col <= 0;
    onNote(
      axis === "row"
        ? header
          ? "The header row cannot be removed; click a cell in the row to remove first."
          : "A sheet keeps at least one row of data, so nothing was removed."
        : header
          ? "The series-name column cannot be removed; click a cell in the column to remove first."
          : "A sheet keeps at least one column of data, so nothing was removed.",
    );
    return null;
  }
  return axis === "row"
    ? { ...cursor, row: Math.min(cursor.row, cells.length - 1) }
    : { ...cursor, col: Math.min(cursor.col, cells[0].length - 1) };
}

/**
 * The part of `cells` the grid mounts, and its extent: at most MAX_SHEET_CELLS of it (a window from the top-left
 * cell), while the model holds all of it, so an edit lands on the same cell of the whole sheet.
 */
function mountedPart(cells: string[][]): { rows: string[][]; shown: { rows: number; cols: number } } {
  const win = sheetWindow(cells);
  if (!win) return { rows: cells, shown: { rows: cells.length, cols: cells[0]?.length ?? 0 } };
  const rows = cells.slice(0, win.rows).map((r) => r.slice(0, win.cols));
  return { rows, shown: { rows: win.rows, cols: win.cols } };
}

/** Said whenever a sheet that is only shown in part is put in (a chart opened, an undo, a template). */
function sayWindow(
  cells: string[][],
  onNote: (message: string, params?: Record<string, string | number>) => void,
): void {
  const win = sheetWindow(cells);
  if (win) onNote(...windowNote(win, cells));
}

/** Where focus is inside the grid, as something that survives the grid being rebuilt: the cell it is on, or which of the buttons under the table. */
function focusPlace(host: HTMLElement): { cell: [number, number] } | { button: number } | null {
  const el = document.activeElement;
  if (!(el instanceof HTMLElement) || !host.contains(el)) return null;
  if (el instanceof HTMLInputElement && el.dataset.row !== undefined)
    return { cell: [Number(el.dataset.row), Number(el.dataset.col)] };
  const at = Array.from(host.querySelectorAll(".sheet-controls button")).indexOf(el);
  return at >= 0 ? { button: at } : null;
}

/** Put focus back where `focusPlace` found it — the nearest cell that is still there. */
function restoreFocus(host: HTMLElement, cells: string[][], place: NonNullable<ReturnType<typeof focusPlace>>): void {
  if ("button" in place) {
    host.querySelectorAll<HTMLButtonElement>(".sheet-controls button")[place.button]?.focus();
    return;
  }
  const row = Math.min(place.cell[0], cells.length - 1);
  const col = Math.min(place.cell[1], (cells[row]?.length ?? 1) - 1);
  host.querySelector<HTMLInputElement>(`input[data-row="${row}"][data-col="${col}"]`)?.focus();
}

/**
 * Put focus on the header of column `col` and bring it into view: a column added at the cursor of a wide sheet may land
 * past the edge of the grid's own scroll box, and the header is where the person names it.
 */
function focusColumnHeader(host: HTMLElement, col: number): void {
  const header = host.querySelector<HTMLInputElement>(`input[data-row="0"][data-col="${col}"]`);
  header?.focus();
  header?.scrollIntoView?.({ block: "nearest", inline: "nearest" });
}

/** From this many columns (the label column counted) a grid gets readable minimum widths and scrolls in its own box. */
const WIDE_FROM = 6;

/** Where the grid's own scroll box is scrolled to, so a rebuilt grid can be put back there. */
function scrollOf(host: HTMLElement): { left: number; top: number } | null {
  const box = host.querySelector<HTMLElement>(".sheet-scroll");
  return box && { left: box.scrollLeft, top: box.scrollTop };
}

/**
 * The grid, in a box of its own, in the host. From `WIDE_FROM` columns each has a readable minimum width (`--sheet-col`
 * and the row-label `--sheet-first`, in taskpane.css) and the grid scrolls sideways inside this box, never the pane;
 * the label column and header row are `position: sticky`. The table carries its column count (`--cols`) because a
 * fixed-layout table takes its minimum width from the CSS, not its cells. The last grid's scroll is put back (`at`).
 */
function placeGrid(host: HTMLElement, table: HTMLTableElement, cols: number, at: { left: number; top: number } | null) {
  table.style.setProperty("--cols", String(cols));
  const box = document.createElement("div");
  box.className = cols >= WIDE_FROM ? "sheet-scroll wide" : "sheet-scroll";
  box.appendChild(table);
  host.appendChild(box);
  if (at) {
    box.scrollLeft = at.left;
    box.scrollTop = at.top;
  }
}

/** The grid's new size, for a screen reader, whose focus stays on the button. */
function saySize(cells: string[][]): void {
  const said = document.getElementById("sheet-said");
  if (said)
    said.textContent = t(
      "The sheet now has {rows} and {cols} of data.",
      countedRowsAndColumns(cells.length - 1, cells[0].length - 1),
    );
}

/**
 * Editable datasheet grid: an HTML table of inputs with Excel-style TSV paste.
 * Calls onChange with the raw sheet on every edit.
 */
export function mountDatasheet(
  host: HTMLElement,
  sheet: SheetModel,
  /** `typed` is the cell a keystroke landed in, so the owner can fold a run of typing into one undo step. */
  onChange: (sheet: SheetModel, typed?: { row: number; col: number }) => void,
  onStructure: (change: SheetStructureChange) => void = () => {},
  /**
   * Something the sheet needs to say, not just do (the European paste rewrites the user's data). Optional; the pane
   * passes its own `note`. `message` is an EN catalogue key with {placeholders} filled from `params` after
   * translation, so a count is not baked into the key.
   */
  onNote: (message: string, params?: Record<string, string | number>, untilEdit?: boolean) => void = () => {},
  /** Whether the owner follows which columns are scatter points (a nudge numbered among them); asked before every edit, since finding them reads the whole sheet. */
  tracksPoints: () => boolean = () => true,
  /** Whether the chart is a waterfall, the one kind that takes `e`, `=` and `σ` in a cell as totals rather than text. */
  isWaterfall: () => boolean = () => false,
): { setSheet(next: SheetModel, sameChart?: boolean): void } {
  let model = sheet;
  /**
   * The cell the person is in (`watchChosenCell`), so row/column operations act there. Null when no mounted cell holds it (a new chart was
   * opened in a window, or the grid was rebuilt smaller): "− Row" / "− Column" then say so rather than delete a row the
   * grid never showed.
   */
  let cursor: { row: number; col: number } | null = { row: 1, col: 1 };
  const chosen = watchChosenCell(host, (cell) => (cursor = cell));
  /** The rows and columns of `model` the grid mounts: all of them unless the sheet is past the cell budget (a window). */
  let shown = { rows: 0, cols: 0 };

  function render() {
    // The grid is rebuilt from scratch and the focused element goes with it (focus would fall to the page), so focus is put back on the same cell or button.
    const place = focusPlace(host);
    const kept = scrollOf(host);
    const mounted = mountedPart(model.cells);
    shown = mounted.shown;
    if (cursor && (cursor.row >= shown.rows || cursor.col >= shown.cols)) cursor = null;
    host.innerHTML = "";
    const table = document.createElement("table");
    table.className = "datasheet";
    mounted.rows.forEach((row, ri) => {
      const tr = document.createElement("tr");
      row.forEach((cell, ci) => {
        const td = document.createElement("td");
        const input = document.createElement("input");
        input.value = showBreaks(cell);
        wireBreakCopy(input, true);
        input.dataset.row = String(ri);
        input.dataset.col = String(ci);
        if (ri === 0 || ci === 0) input.classList.add("header");
        // Nothing is typed in the corner, but a whole table with its headings is pasted there: a disabled box would take no focus, and so no paste.
        if (ri === 0 && ci === 0) input.readOnly = true;
        input.setAttribute("aria-label", cellName(model.cells, ri, ci));
        input.addEventListener("input", () => {
          editCell(model.cells, ri, ci, keptText(readBreaks(input.value), ri, ci), onStructure, tracksPoints());
          if (ri === 0 || ci === 0) relabelUnder(host, model.cells, ri, ci);
          onChange(model, { row: ri, col: ci });
        });
        wireTypedDecimal(
          input,
          ri,
          ci,
          () => model.cells,
          isWaterfall,
          () => onChange(model, { row: ri, col: ci }),
          onNote,
        );
        input.addEventListener("focus", () => chosen.onFocus({ row: ri, col: ci }));
        input.addEventListener("keydown", (e) => handleNav(host, shown, e, ri, ci, input));
        input.addEventListener("paste", (e) => handlePaste(e, ri, ci));
        td.appendChild(input);
        tr.appendChild(td);
      });
      table.appendChild(tr);
    });
    placeGrid(host, table, shown.cols, kept);

    const controls = document.createElement("div");
    controls.className = "sheet-controls";
    // Row/column operations act at the cursor (insert after / delete at).
    controls.append(
      button("+ Row", "+ Row: add a row", () => {
        const full = growNote(model.cells, "row");
        if (full) return onNote(...full);
        const at = Math.min((cursor?.row ?? model.cells.length - 1) + 1, model.cells.length);
        const si = insertSeriesRow(model.cells, at);
        shiftFormulas(model.cells, { axis: "row", op: "insert", at });
        onStructure({ kind: "series-insert", index: si, names: seriesNamesOf(model) });
        resized();
      }),
      button("+ Column", "+ Column: add a column", () => {
        const full = growNote(model.cells, "col");
        if (full) return onNote(...full);
        const at = Math.min((cursor?.col ?? model.cells[0].length - 1) + 1, model.cells[0].length);
        insertColumn(model.cells, at, onStructure);
        resized();
        focusColumnHeader(host, at);
      }),
      removeButton("− Row", "− Row: remove the row", "row"),
      removeButton("− Column", "− Column: remove the column", "col"),
      button("⇄ Transpose", "Transpose", () => {
        // A transpose past what a chart holds would drop series without a word, so it is refused; so is one of a sheet only shown in part.
        const over = windowRefusal(model.cells) ?? transposeOverflow(model.cells);
        if (over) return onNote(...over);
        model = transposeAndReport(model, onStructure);
        resized();
      }),
    );
    host.appendChild(controls);
    if (place) restoreFocus(host, model.cells, place);
  }

  function handlePaste(e: ClipboardEvent, ri: number, ci: number) {
    const text = pastedText(e, onNote);
    if (text === null) return;
    // Quoted TSV, one trailing terminator (`parseClipboardGrid`). Interior blanks are kept: in a single-column copy a
    // blank cell is an empty line, and dropping it pulls every later value onto the wrong category.
    const { grid, cut, budget } = fitBlock(parseClipboardBlock(text), ri, ci, model.cells);
    // A single cell is the browser's default paste, unless it is a number the pane rewrites out of the European
    // convention ("1.234,5" would otherwise be a gap); `looksEuropean` is as sure of one cell as of a column when it is "987,5".
    const oneCell = !cut && isPlainCell(text, grid) && !looksEuropean(dataCells(grid, ri, ci));
    // The browser pastes the clipboard's plain text, and a clipboard of HTML alone has none: that text is put in here.
    const fromHtml = !e.clipboardData?.getData("text/plain") && !!e.clipboardData?.getData("text/html");
    const atCorner = ri === 0 && ci === 0;
    if (oneCell && !atCorner && !hasStandIn(text) && !fromHtml) return;
    e.preventDefault();
    if (oneCell) {
      if (atCorner) return;
      insertShown(e.currentTarget as HTMLInputElement, grid[0][0]);
      // setRangeText fires no change event, which is where a typed cell says it: the sheet has the text now.
      sayAll(onNote, gapNotes(model.cells, grid, ri, ci, isWaterfall()), true);
      return;
    }
    // A block can blank a series row, fill a separator or append rows, and the owner's per-series colours and types
    // follow the series by position, so the rows that changed hands are reported, as the buttons report theirs.
    const was = seriesRows(model.cells);
    const namesBefore = seriesNamesOf(model);
    const firstCategory = model.cells[0]?.[1];
    // A block can blank an X or a Y, or fill one: the scatter labels are numbered among the points.
    const converted = reportingPointFlips(
      model.cells,
      onStructure,
      () => pasteGrid(model.cells, grid, ri, ci),
      tracksPoints(),
    );
    reportRowFlips(was, model.cells, onStructure, namesBefore);
    // Another first category with its numbers is another table. The same one with new numbers, or its name alone, is not.
    if (ri === 0 && grid.length > 1 && model.cells[0]?.[1] !== firstCategory) onStructure({ kind: "replace" });
    render();
    onChange(model);
    const notes: SheetNote[] = [];
    if (cut) notes.push(budget ? blockNote(grid, !!sheetWindow(model.cells)) : cutNote(grid));
    // Said, not just done: rewriting the user's cells in an inferred convention is a judgement about their data and has to be visible.
    if (converted) notes.push(europeanNote(converted));
    const gaps = gapNotes(model.cells, grid, ri, ci, isWaterfall());
    pushAll(notes, gaps);
    // The formula and text-cells notes speak of the sheet as it is now, so they end at the next edit or undo, alone or
    // together; joined with a cut or a rewrite (about the paste) the whole note stays, so "the rest was left out" does not go early.
    sayAll(onNote, notes, gaps.length > 0 && notes.length === gaps.length);
  }

  /** A button changed the grid's size: drawn, handed on and said. */
  function resized() {
    render();
    onChange(model);
    saySize(model.cells);
  }

  function removeButton(label: string, spoken: string, axis: "row" | "col"): HTMLButtonElement {
    return button(label, spoken, () => {
      // What goes takes its own broken formulas along, so they are not in the count before.
      const before = countLostReferences(model.cells, axis, cursor?.[axis]);
      const at = removeAtCursor(model.cells, cursor, axis, onStructure, onNote);
      if (!at) return;
      cursor = at;
      resized();
      // A formula that named what was removed gives no number now, and its cell reads as a gap.
      const broken = countLostReferences(model.cells) - before;
      if (broken > 0) onNote(...noNumberNote(broken), true);
    });
  }

  /** `spoken` is the name a screen reader says for a `label` that starts with a sign. */
  function button(label: string, spoken: string, onClick: () => void): HTMLButtonElement {
    const b = document.createElement("button");
    b.type = "button";
    b.textContent = label;
    b.setAttribute("aria-label", spoken);
    b.addEventListener("click", onClick);
    return b;
  }

  render();
  return {
    setSheet(next: SheetModel, sameChart = false) {
      model = next;
      const last = { row: model.cells.length - 1, col: (model.cells[0]?.length ?? 1) - 1 };
      // An undo is about the same chart: the cell stays the one clicked, or the last there is. In a new chart the old cell means
      // nothing. A windowed one has no cursor until a cell is clicked.
      if (sameChart && cursor) cursor = { row: Math.min(cursor.row, last.row), col: Math.min(cursor.col, last.col) };
      else cursor = sheetWindow(model.cells) ? null : { row: 1, col: 1 };
      render();
      sayWindow(model.cells, onNote);
    },
  };
}
