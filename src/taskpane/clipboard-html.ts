/**
 * A table out of a clipboard that carries HTML and no plain text.
 *
 * Excel and Word put both on the clipboard, and the datasheet reads the plain text. Some sources (a web page's table in a
 * browser that was asked for the rich flavour only, a Teams or Outlook table, a screen reader's copy) put the `text/html`
 * flavour alone, and `getData("text/plain")` is then "": nothing happened, and nothing was said. The first `<table>` of that
 * HTML is read into the same text Excel would have written (tab between cells, a line per row, a cell with a tab, a line break
 * or a quote in it wrapped in quotes), so the one reader of pasted text, `parseClipboardBlock`, takes it from there.
 *
 * THE HTML IS NOT TRUSTED AND NEVER REACHES THE PANE'S PAGE. `DOMParser` makes a document with no window: no script in it runs, no
 * event handler is called and no picture is fetched, and what leaves this file is the cells' text, which the datasheet puts in input
 * values. Checked in Chrome on 2026-12-23 with a table carrying an `onerror` and a script: nothing ran when it was read this way, and
 * it did run when the same table was put on a page. CodeQL flags the parse as cross-site scripting; that is a false positive, and it
 * stays one only while no node of this document is ever put into the pane's own.
 */
import { MAX_SHEET_COLS, MAX_SHEET_ROWS } from "./clipboard-grid";

const BLOCKS =
  "p, div, li, ul, ol, dl, dt, dd, blockquote, pre, h1, h2, h3, h4, h5, h6, section, article, figure, table, tr, td, th";
/** Marks where a block starts or ends in the cell's text: the null character, which an HTML parser never lets into a text. */
const EDGE = "\0";
/** Marks a line break that is seen (a `<br>`, a line of a `<pre>`): the source's own line breaks are only spaces. A control character, which no text is written with. */
const BREAK = "\u0001";

/** The cell's own words: line breaks that are seen kept, a line break between blocks (as for a `<br>`), runs of other whitespace made one space, and no script or style text, which nobody saw. */
function cellText(cell: Element): string {
  for (const unseen of Array.from(cell.querySelectorAll("script, style, template"))) unseen.remove();
  for (const br of Array.from(cell.querySelectorAll("br"))) br.replaceWith(BREAK);
  for (const pre of Array.from(cell.querySelectorAll("pre"))) {
    if (pre.parentElement?.closest("pre")) continue;
    const walk = pre.ownerDocument.createTreeWalker(pre, 4);
    for (let n = walk.nextNode(); n; n = walk.nextNode()) n.nodeValue = (n.nodeValue ?? "").split("\n").join(BREAK);
  }
  for (const block of Array.from(cell.querySelectorAll(BLOCKS))) {
    block.prepend(EDGE);
    block.append(EDGE);
  }
  return (cell.textContent ?? "")
    .split(EDGE)
    .map((part) =>
      part
        .replace(/\s+/g, " ")
        .split(BREAK)
        .map((line) => line.trim())
        .join("\n")
        .trim(),
    )
    .filter(Boolean)
    .join("\n");
}

/** One cell as the clipboard writes it: quoted when it holds a tab, a line break or a quote. */
const quoted = (text: string): string => (/[\t\n"]/.test(text) ? `"${text.replace(/"/g, '""')}"` : text);

/** One row and one column more than a sheet holds: what the reader after this needs to see to say the paste was cut. */
const ROW_BOUND = MAX_SHEET_ROWS + 1;
const COL_BOUND = MAX_SHEET_COLS + 1;

/**
 * The first table of `html` (the table inside it when it is one cell that holds another) as tab-separated text, or `null` when there is none (or it holds no cell). A cell with a
 * `colspan` is followed by that many blanks less one, so the columns after it stay where they were. Bounded WHILE it is built, not
 * after: a page can put a million cells, or a thousand `colspan`s of 1000, on a clipboard that carries no plain text.
 */
export function tableTextFromHtml(html: string): string | null {
  if (!html || !/<table[\s>]/i.test(html)) return null;
  const table = new DOMParser().parseFromString(html, "text/html").querySelector("table");
  if (!table) return null;
  return tableText(withoutLayout(table));
}

/**
 * A layout table (an e-mail's frame) is one cell that holds the real table: it gives way to it. A real table with a small
 * table in one of several cells stays the outer one. Bounded, for a page that nests a hundred.
 */
function withoutLayout(outer: HTMLTableElement): HTMLTableElement {
  let table = outer;
  for (let depth = 0; depth < 8 && table.rows.length === 1 && table.rows[0].cells.length === 1; depth++) {
    const inner = table.rows[0].cells[0].querySelector("table");
    if (!inner) break;
    table = inner;
  }
  return table;
}

/** The cells of `table` as tab-separated text, or `null` when none holds anything. */
function tableText(table: HTMLTableElement): string | null {
  const rows: string[][] = [];
  // Column -> the first row a `rowspan` above no longer covers there. A number per column, whatever the span: a rowspan of a
  // million costs one entry, and the walk is bounded by the rows and columns a sheet holds.
  const covered = new Map<number, number>();
  // A rowspan ends with its row group (thead, tbody, tfoot): row -> the first row of the next group.
  const groupEnd: number[] = [];
  for (let r = table.rows.length - 1, next = r + 1, group: Element | null = null; r >= 0; r--) {
    const parent = table.rows[r].parentElement;
    if (parent !== group) [group, next] = [parent, r + 1];
    groupEnd[r] = next;
  }
  for (let r = 0; r < table.rows.length && rows.length < ROW_BOUND; r++) {
    const cells = table.rows[r].cells;
    const row: string[] = [];
    // The columns a cell above reaches down into are blank here, and the cells of this row go to the right of them.
    const skipCovered = () => {
      while (row.length < COL_BOUND && (covered.get(row.length) ?? 0) > r) row.push("");
    };
    for (let c = 0; c < cells.length && row.length < COL_BOUND; c++) {
      skipCovered();
      if (row.length >= COL_BOUND) break;
      const cell = cells[c] as HTMLTableCellElement;
      const at = row.length;
      row.push(quoted(cellText(cell)));
      // The element's own reading of the attribute (`colSpan`, `rowSpan`): "1e3" is 1, not 1000. A rowspan of 0 runs to the end of its row group.
      const across = Math.min(Math.max(cell.colSpan || 1, 1), 1000);
      for (let k = 1; k < across && row.length < COL_BOUND; k++) row.push("");
      const down = cell.rowSpan === 0 ? ROW_BOUND : Math.min(cell.rowSpan, ROW_BOUND);
      if (down > 1)
        for (let k = 0; k < across && at + k < COL_BOUND; k++) covered.set(at + k, Math.min(r + down, groupEnd[r]));
    }
    skipCovered();
    rows.push(row);
  }
  if (!rows.some((r) => r.some((c) => c !== ""))) return null;
  return rows.map((r) => r.join("\t")).join("\r\n") + "\r\n";
}
