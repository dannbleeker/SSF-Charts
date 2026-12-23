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

/** The cell's own words: line breaks kept, runs of other whitespace made one space, and no script or style text, which nobody saw. */
function cellText(cell: Element): string {
  for (const unseen of Array.from(cell.querySelectorAll("script, style, template"))) unseen.remove();
  for (const br of Array.from(cell.querySelectorAll("br"))) br.replaceWith("\n");
  return (cell.textContent ?? "")
    .replace(/[^\S\n]+/g, " ")
    .replace(/ ?\n ?/g, "\n")
    .trim();
}

/** One cell as the clipboard writes it: quoted when it holds a tab, a line break or a quote. */
const quoted = (text: string): string => (/[\t\n"]/.test(text) ? `"${text.replace(/"/g, '""')}"` : text);

/**
 * The first table of `html` as tab-separated text, or `null` when there is none (or it holds no cell). A cell with a
 * `colspan` is followed by that many blanks less one, so the columns after it stay where they were.
 */
export function tableTextFromHtml(html: string): string | null {
  if (!html || !/<table[\s>]/i.test(html)) return null;
  const table = new DOMParser().parseFromString(html, "text/html").querySelector("table");
  if (!table) return null;
  const rows: string[][] = [];
  for (const tr of Array.from(table.rows)) {
    const row: string[] = [];
    for (const cell of Array.from(tr.cells)) {
      row.push(quoted(cellText(cell)));
      const span = Math.min(Math.max(Number(cell.getAttribute("colspan")) || 1, 1), 1000);
      for (let k = 1; k < span; k++) row.push("");
    }
    rows.push(row);
  }
  if (!rows.some((r) => r.some((c) => c !== ""))) return null;
  return rows.map((r) => r.join("\t")).join("\r\n") + "\r\n";
}
