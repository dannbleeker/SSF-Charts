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
 * Only what would EXTEND the sheet past what a chart holds is cut. A sheet may already be longer than
 * `MAX_SHEET_ROWS` (a transposed one has a row per category: 365 days is 366 rows), and a block that lands inside
 * what is there replaces cells and adds none, so it is never cut: the sheet's own size raises the limit.
 *
 * Then the CELL budget (`MAX_SHEET_CELLS`): the sheet the block would leave may not pass it. `budget` says that
 * was what cut it, for the note.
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
 * The text of a paste: the clipboard's plain text, or when it has none and carries HTML, the text of that HTML's first table. `null`
 * when the paste is answered here: HTML with no table in it, which pastes nothing and says so (it was silently nothing).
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
 * What a paste says, as ONE note: the note line holds one note and a later one replaces an earlier, so notes said one after another
 * hid each other (a cut block's "the rest was left out" went under "rewrote 1 cell"). Said in the order given: data left out first.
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
  changed: () => void,
  said: (message: string, params: { n: number }, untilEdit?: boolean) => void,
): void {
  input.addEventListener("change", () => {
    const out = typedDecimal(readBreaks(input.value), ri, ci);
    if (out === null) {
      // A formula that gives no number is a gap in the chart: said on leaving the cell, not on each keystroke.
      if (countNoNumberFormulas(cells(), ri, ci, 1, 1)) said(...noNumberNote(1), true);
      return;
    }
    cells()[ri][ci] = out;
    input.value = showBreaks(out);
    changed();
    said(...europeanNote(1));
  });
}

/**
 * Text with a real "↵" or word joiner, pasted into one cell: the box would read it back as a line break, so it goes in as
 * the box shows it, at the caret and over the selection like an ordinary paste, through the box's own input listener
 * (one edit, one undo step).
 */
function insertShown(box: HTMLInputElement, text: string): void {
  box.setRangeText(showBreaks(text), box.selectionStart ?? 0, box.selectionEnd ?? 0, "end");
  box.dispatchEvent(new InputEvent("input", { bubbles: true, inputType: "insertFromPaste" }));
}

/**
 * The pasted block with the cells that land on a LABEL blanked: row 0 is the
 * category names and column 0 the series names, and a name is text. "0,5" as a bin
 * label, "1.000" as a series called that, are words, and rewriting them into
 * "0.5" / "1000" changed what the axis said; they are also not evidence about how
 * the numbers beside them are written, so they are left out of that vote too.
 */
function dataCells(grid: string[][], ri: number, ci: number): string[][] {
  return grid.map((row, dr) => row.map((v, dc) => (ri + dr === 0 || ci + dc === 0 ? "" : v)));
}

/**
 * Write a pasted block into the sheet at (`ri`, `ci`), growing it to fit, and
 * return how many cells were rewritten out of the European convention.
 */
function pasteGrid(cells: string[][], grid: string[][], ri: number, ci: number): number {
  /**
   * DECIDED ONCE, FOR THE WHOLE BLOCK, because that is the only place the
   * evidence exists. A single cell cannot say whether "1.234" is a thousand
   * or a fraction; a paste that also carries "987,5" can. See `looksEuropean`.
   */
  const european = looksEuropean(dataCells(grid, ri, ci));
  let converted = 0;
  const grewFrom = cells.length;
  // THE SHEET GROWS ONCE, before anything is written: every row padded to the
  // widest column the block writes, then the rows it runs past the end
  // appended as wide as the header row. This padded every row of the sheet for
  // every pasted CELL, so a block cost pasted cells times rows: 83ms for a
  // 2000x20 block and 129ms for a 10,000-value column, against 1ms now. The end state is the one the
  // per-cell loop reached, which fix-p3-datasheet.test.ts keeps as the
  // definition and checks against.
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
      // Rewritten into the GRID, so the reading is visible and correctable —
      // see `fromEuropeanNumber`. A cell that is not a European number in the
      // first place comes back identical, so `converted` counts only what
      // actually moved.
      const stored = european && r > 0 && c > 0 ? fromEuropeanNumber(val) : val;
      if (stored !== val) converted++;
      cells[r][c] = stored;
    });
  });
  // A row this paste APPENDED and left FULLY blank is `sheetToData`'s stack
  // separator, so pasting a column that runs past the end of the sheet with a
  // gap in it — an ordinary Excel spacer row — split one stacked column into
  // two side-by-side sub-stacks. No error, no cue. "+ Row" is guarded against
  // creating exactly this row and says so in its own comment; paste grows
  // rows too and never was.
  //
  // Seeded rather than dropped: the blank row is what keeps every later value
  // on the category it was pasted against, which is a separate bug this file
  // already fixed once. A row with a name and no numbers is an empty series,
  // which is what the user pasted.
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
 * EVERY CELL SAYS WHERE IT IS, because a screen reader has nothing else to go
 * on. These are bare `<input>`s in bare `<td>`s — no label, no `<th>`, no
 * caption — so the pane's primary data-entry surface announced "edit, blank"
 * twenty times over, and a keyboard user had no way to tell the 2023 column from
 * the 2024 one.
 *
 * Named from the sheet's OWN headers, which is what a sighted user reads off the
 * first row and column: "Enterprise, 2024". The header cells name themselves by
 * axis instead — their own text is already the label, and repeating it would
 * announce "2024, 2024".
 *
 * Asked again on every render AND on every keystroke in a header cell
 * (`relabelUnder`): renaming a series has to rename the cells under it, and typing
 * the name is the ordinary way to rename one — which never rebuilds the grid, so
 * a name set only at render time went on announcing "Enterprise, 2022" under a
 * row the person had just retitled "Sales" until a button rebuilt the grid.
 */
function cellName(cells: string[][], ri: number, ci: number): string {
  const rowName = cells[ri]?.[0]?.trim();
  const colName = cells[0]?.[ci]?.trim();
  return ri === 0 && ci === 0
    ? "Corner cell, not editable"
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
  // A KEY THAT BELONGS TO AN IME is not navigation. During a composition (Japanese,
  // Chinese, Korean) Enter commits the text and the arrows pick a candidate; the
  // browser reports that as `isComposing`, or as keyCode 229 where composition has
  // already ended by the time keydown fires. Moving the cell here took the person out
  // of the box mid-word and left the candidate window open over the wrong cell.
  if (isImeKey(e)) return;
  // Ctrl, Alt or Meta with a key, and Shift with an arrow (a selection), are the input's own: the caret moves, the browser's shortcuts run.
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
 * "− Row" / "− Column" at the cursor: the cursor to keep, or null when nothing went. Removing the last row or column leaves
 * it on the last one that is left (past the grid it was dropped, and every later press did nothing and said nothing). With no
 * cursor it says what to do.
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
    // The only two reasons: the cursor is in the header row or the series-name column, or the sheet is at its minimum.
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
 * The part of `cells` the grid mounts, and its extent. Whatever handed the grid a sheet, it MOUNTS at most
 * MAX_SHEET_CELLS of it (a window from the top-left cell) and holds all of it: an edit lands on the same cell of
 * the whole sheet, and nothing is cut from the data.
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
  if (win) onNote(...windowNote(win));
}

/**
 * Where focus is inside the grid, as something that survives the grid being
 * rebuilt: the cell it is on, or which of the buttons under the table it is.
 */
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
 * Put focus on the header of column `col` and bring it into view. A column added to a wide sheet is added at the cursor, which
 * may be anywhere in a grid that scrolls in a box of its own: it used to appear past the edge of that box and nothing said so.
 * The header is where the person names it, so that is where focus goes.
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
 * The grid, in a box of its own, in the host.
 *
 * A sheet of eight or more columns used to be squeezed into the pane's width, so a cell of 24 columns was 0 px wide
 * and nothing in it could be read. From `WIDE_FROM` columns each has a readable minimum width (`--sheet-col`, and the
 * row-label column `--sheet-first`; both in taskpane.css) and the grid scrolls sideways INSIDE this box, never the pane. The
 * label column and the header row are `position: sticky` in it. The table says how many columns it has
 * (`--cols`), because a fixed-layout table takes its minimum width from the CSS and not from its cells. The scroll
 * the last grid had is put back (`at`), and the caller then focuses a cell, which scrolls it into view.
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
   * Something the sheet needs to SAY, not just do.
   *
   * Added for the European paste: rewriting "1.234" to "1234" in the user's grid
   * is a judgement about their data, and a judgement made in silence is the
   * thing this fix exists to stop. Optional so no existing caller changes, and
   * the pane passes its own `note`.
   *
   * `message` is an EN catalogue KEY carrying {placeholders}, filled from
   * `params` after translation — the same shape every other pane note uses. The
   * count must not be interpolated here: baking it in would make "2 cells" and
   * "3 cells" two different keys, and neither would ever be translated.
   */
  onNote: (message: string, params?: Record<string, string | number>, untilEdit?: boolean) => void = () => {},
  /** Whether the owner follows which columns are scatter points (a nudge numbered among them); asked before every edit, since finding them reads the whole sheet. */
  tracksPoints: () => boolean = () => true,
  /** Whether the chart is a waterfall, the one kind that takes `e`, `=` and `σ` in a cell as totals rather than text. */
  isWaterfall: () => boolean = () => false,
): { setSheet(next: SheetModel): void } {
  let model = sheet;
  /**
   * Last focused cell, so row/column operations act at the cursor. NULL when no mounted cell holds it: a new chart
   * was opened in a window, or the grid was rebuilt smaller than the cell the cursor was on. "− Row" / "− Column"
   * then say so rather than delete a row or column the grid never showed.
   */
  let cursor: { row: number; col: number } | null = { row: 1, col: 1 };
  /** The rows and columns of `model` the grid mounts: all of them unless the sheet is past the cell budget (a window). */
  let shown = { rows: 0, cols: 0 };

  function render() {
    // THE GRID IS REBUILT FROM SCRATCH, AND THE ELEMENT THE PERSON WAS ON GOES WITH
    // IT. After a paste, "+ Row" or "- Row", "+/- Column", Transpose, Ctrl+Z and
    // Ctrl+Y keyboard focus fell to the page: the next arrow key or character
    // went nowhere until a cell was clicked, and a keyboard user who had pressed a
    // button lost their place in the pane. Measured: `activeElement` was BODY after
    // each of them. The way out is back to the same cell or button.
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
        if (ri === 0 && ci === 0) input.disabled = true;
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
          () => onChange(model, { row: ri, col: ci }),
          onNote,
        );
        input.addEventListener("focus", () => {
          cursor = { row: ri, col: ci };
        });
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
      button("+ Row", () => {
        const full = growNote(model.cells, "row");
        if (full) return onNote(...full);
        const at = Math.min((cursor?.row ?? model.cells.length - 1) + 1, model.cells.length);
        const si = insertSeriesRow(model.cells, at);
        shiftFormulas(model.cells, { axis: "row", op: "insert", at });
        onStructure({ kind: "series-insert", index: si, names: seriesNamesOf(model) });
        render();
        onChange(model);
      }),
      button("+ Column", () => {
        const full = growNote(model.cells, "col");
        if (full) return onNote(...full);
        const at = Math.min((cursor?.col ?? model.cells[0].length - 1) + 1, model.cells[0].length);
        insertColumn(model.cells, at, onStructure);
        render();
        onChange(model);
        focusColumnHeader(host, at);
      }),
      removeButton("− Row", "row"),
      removeButton("− Column", "col"),
      button("⇄ Transpose", () => {
        // A transpose past what a chart holds would drop series without a word: refuse it. So is one of a sheet
        // that is only shown in part.
        const over = windowRefusal(model.cells) ?? transposeOverflow(model.cells);
        if (over) return onNote(...over);
        model = transposeAndReport(model, onStructure);
        render();
        onChange(model);
      }),
    );
    host.appendChild(controls);
    if (place) restoreFocus(host, model.cells, place);
  }

  function handlePaste(e: ClipboardEvent, ri: number, ci: number) {
    const text = pastedText(e, onNote);
    if (text === null) return;
    // Quoted TSV, and exactly one trailing terminator — see `parseClipboardGrid`.
    // Interior blanks are kept, because in a single-column copy a blank cell IS
    // an empty line and dropping it pulls every later value onto the wrong
    // category. (A multi-column blank row arrives as "\t\t", which is why that
    // only ever bit single-column pastes.)
    const { grid, cut, budget } = fitBlock(parseClipboardBlock(text), ri, ci, model.cells);
    // Single cell — default behavior, unless it is a number the pane has to
    // rewrite out of the European convention. A Danish Excel's "1.234,5" copied
    // as one cell was taken over (it carries a terminator) and converted, and
    // the browser's default would leave it as a gap; `looksEuropean` is as sure
    // of one cell as of a column when the cell is "987,5".
    const oneCell = !cut && isPlainCell(text, grid) && !looksEuropean(dataCells(grid, ri, ci));
    // The browser pastes the clipboard's plain text, and a clipboard of HTML alone has none: that text is put in here.
    const fromHtml = !e.clipboardData?.getData("text/plain") && !!e.clipboardData?.getData("text/html");
    if (oneCell && !hasStandIn(text) && !fromHtml) return;
    e.preventDefault();
    if (oneCell) {
      insertShown(e.currentTarget as HTMLInputElement, grid[0][0]);
      // setRangeText fires no change event, which is where a typed cell says it: the sheet has the text now (the input listener).
      if (countNoNumberFormulas(model.cells, ri, ci, 1, 1)) onNote(...noNumberNote(1), true);
      return;
    }
    // A block can blank a series row, fill a separator or append rows, and the
    // owner's per-series colours and types follow the series BY POSITION — so the
    // rows that changed hands are reported, exactly as the buttons report theirs.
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
    // SAID, not just done. The pane read the user's numbers in a convention it
    // inferred, and rewrote their cells to match — that is a judgement about
    // their data and it has to be visible. The count is what makes it checkable:
    // it names how many cells moved, and they are all on screen.
    if (converted) notes.push(europeanNote(converted));
    // A formula that gives no number is a gap in the chart, and a pasted block can hold many: said once, after the paste.
    const wide = grid.reduce((w, r) => Math.max(w, r.length), 0);
    const noNumber = countNoNumberFormulas(model.cells, ri, ci, grid.length, wide);
    if (noNumber) notes.push(noNumberNote(noNumber));
    // A value cell that holds text becomes a gap: said as the Excel page says it (`sheet-model.ts`), once, after the other notes.
    const textCells = countTextCells(model.cells, grid, ri, ci, isWaterfall());
    if (textCells) notes.push([pluralKey(textCells, TEXT_CELLS_ONE, TEXT_CELLS_MANY), { n: textCells }]);
    // The formula note and the text-cells note speak of the sheet as it is NOW, so they end at the next edit or undo. Said alone (or the two
    // together) they are so; joined with a cut or a rewrite (which are about the paste, and must stay) the whole note stays, because "the
    // rest was left out" must not go early.
    const aboutNow = (noNumber > 0 ? 1 : 0) + (textCells > 0 ? 1 : 0);
    sayAll(onNote, notes, aboutNow > 0 && notes.length === aboutNow);
  }

  function removeButton(label: string, axis: "row" | "col"): HTMLButtonElement {
    return button(label, () => {
      // The formulas with nothing to read, beside the row or column that goes.
      const gone = cursor;
      const lost = (stays: (r: number, c: number) => boolean) =>
        model.cells.reduce(
          (n, row, r) => n + row.filter((t, c) => stays(r, c) && /^\s*=.*#REF!/.test(t ?? "")).length,
          0,
        );
      const before = lost((r, c) => (axis === "row" ? r !== gone?.row : c !== gone?.col));
      const at = removeAtCursor(model.cells, cursor, axis, onStructure, onNote);
      if (!at) return;
      cursor = at;
      render();
      onChange(model);
      // A formula that named what was removed gives no number now, and its cell reads as a gap.
      const broken = lost(() => true) - before;
      if (broken > 0) onNote(...noNumberNote(broken), true);
    });
  }

  function button(label: string, onClick: () => void): HTMLButtonElement {
    const b = document.createElement("button");
    b.type = "button";
    b.textContent = label;
    b.addEventListener("click", onClick);
    return b;
  }

  render();
  return {
    setSheet(next: SheetModel) {
      model = next;
      // A new chart: the old cell means nothing in it. A windowed one has no cursor until a cell is clicked.
      cursor = sheetWindow(model.cells) ? null : { row: 1, col: 1 };
      render();
      sayWindow(model.cells, onNote);
    },
  };
}
