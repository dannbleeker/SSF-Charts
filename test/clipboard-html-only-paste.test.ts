// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { mountDatasheet } from "../src/taskpane/datasheet";
import type { SheetModel } from "../src/taskpane/sheet-model";
import { tableTextFromHtml } from "../src/taskpane/clipboard-html";
import { MAX_SHEET_COLS, MAX_SHEET_ROWS } from "../src/taskpane/clipboard-grid";

/**
 * A clipboard with `text/html` and no `text/plain` pasted nothing, and said nothing (nit 6). Its first table is read now, as
 * the text Excel would have written; HTML with no table says that nothing was pasted.
 */
const sheet = (): SheetModel => ({
  cells: [
    ["", "A", "B"],
    ["S1", "1", "2"],
    ["S2", "3", "4"],
  ],
});
const cell = (host: HTMLElement, r: number, c: number) =>
  host.querySelector<HTMLInputElement>(`input[data-row="${r}"][data-col="${c}"]`)!;

function paste(flavours: { "text/plain"?: string; "text/html"?: string }, at = [1, 1]) {
  const host = document.createElement("div");
  let model = sheet();
  const said: { msg: string; params?: Record<string, string | number> }[] = [];
  mountDatasheet(
    host,
    model,
    (m) => (model = m),
    () => {},
    (msg, params) => said.push({ msg, params }),
  );
  const e = new Event("paste", { cancelable: true }) as ClipboardEvent;
  Object.defineProperty(e, "clipboardData", {
    value: { getData: (type: string) => flavours[type as "text/html"] ?? "" },
  });
  cell(host, at[0], at[1]).dispatchEvent(e);
  return { cells: model.cells, said, prevented: e.defaultPrevented };
}

describe("a clipboard that carries only HTML", () => {
  it("fills the cells from its table", () => {
    const html =
      "<table><tr><th>x</th><th>y</th></tr><tr><td>10</td><td>20</td></tr><tr><td>30</td><td>40</td></tr></table>";
    const r = paste({ "text/html": html });
    expect(r.cells.slice(1, 4).map((row) => row.slice(1))).toEqual([
      ["x", "y"],
      ["10", "20"],
      ["30", "40"],
    ]);
    expect(r.prevented, "the browser's own paste would have run on top").toBe(true);
    // The pasted header "x", "y" lands in a series row here (row 1), so those two value cells are text: the one note a paste says.
    expect(r.said.map((m) => m.params)).toEqual([{ n: 2 }]);
    expect(r.said[0].msg).toMatch(/data cells hold no number/);
  });

  it("says that nothing was pasted when the HTML holds no table", () => {
    const before = JSON.stringify(sheet().cells);
    const r = paste({ "text/html": "<p>just <b>words</b></p>" });
    expect(JSON.stringify(r.cells)).toBe(before);
    expect(r.said).toHaveLength(1);
    expect(r.said[0].msg).toMatch(/^Nothing was pasted — the clipboard holds no text and no table/);
  });

  it("CONTROL: plain text beside HTML is read as before, and the HTML is not looked at", () => {
    const r = paste({ "text/plain": "7\t8\r\n9\t10\r\n", "text/html": "<table><tr><td>99</td></tr></table>" });
    expect(r.cells.slice(1, 3).map((row) => row.slice(1))).toEqual([
      ["7", "8"],
      ["9", "10"],
    ]);
  });

  it("CONTROL: an empty clipboard is left to the browser, with no note", () => {
    const r = paste({});
    expect(r.said).toEqual([]);
    expect(r.prevented).toBe(false);
  });
});

describe("tableTextFromHtml", () => {
  it("writes tabs between cells and a line per row, and keeps a cell's line break inside quotes", () => {
    expect(tableTextFromHtml("<table><tr><td>a</td><td>b<br>c</td></tr><tr><td>d</td><td>e</td></tr></table>")).toBe(
      'a\t"b\nc"\r\nd\te\r\n',
    );
  });
  it("quotes a cell holding a quote, doubling it, and reads a tab in the markup as the space it is", () => {
    expect(tableTextFromHtml('<table><tr><td>say "hi"</td><td>a\tb</td></tr></table>')).toBe('"say ""hi"""\ta b\r\n');
  });
  it("keeps the columns after a colspan where they were", () => {
    expect(tableTextFromHtml('<table><tr><td colspan="2">wide</td><td>z</td></tr></table>')).toBe("wide\t\tz\r\n");
  });
  it("keeps later rows in their columns under a rowspan", () => {
    const html =
      "<table><tr><td rowspan=2>Nord</td><td>1</td></tr><tr><td>2</td></tr><tr><td>Syd</td><td>3</td></tr></table>";
    expect(tableTextFromHtml(html)).toBe("Nord\t1\r\n\t2\r\nSyd\t3\r\n");
  });
  it("lets a rowspan and a colspan cover a block, and a rowspan of 0 run to the end of the table", () => {
    const html =
      "<table><tr><td rowspan=2 colspan=2>big</td><td>a</td></tr><tr><td>b</td></tr><tr><td>c</td><td>d</td><td>e</td></tr></table>";
    expect(tableTextFromHtml(html)).toBe("big\t\ta\r\n\t\tb\r\nc\td\te\r\n");
    expect(tableTextFromHtml("<table><tr><td rowspan=0>k</td><td>1</td></tr><tr><td>2</td></tr></table>")).toBe(
      "k\t1\r\n\t2\r\n",
    );
  });
  it("reads a span as the element does: 1e3 is 1, not a thousand columns", () => {
    expect(tableTextFromHtml('<table><tr><td colspan="1e3">a</td><td>b</td></tr></table>')).toBe("a\tb\r\n");
  });
  it("counts a rowspan down past a row too short to reach it", () => {
    const html =
      "<table><tr><td>a</td><td>b</td><td rowspan=2>c</td></tr><tr><td>short</td></tr><tr><td>d</td><td>e</td><td>f</td></tr></table>";
    expect(tableTextFromHtml(html)).toBe("a\tb\tc\r\nshort\r\nd\te\tf\r\n");
  });
  it("ends a rowspan with its row group: the body does not shift under a header cell", () => {
    const html =
      "<table><thead><tr><th rowspan=2>Region</th><th>2024</th></tr></thead><tbody><tr><td>Nord</td><td>5</td></tr></tbody></table>";
    expect(tableTextFromHtml(html)).toBe("Region\t2024\r\nNord\t5\r\n");
    const zero =
      "<table><thead><tr><th rowspan=0>R</th><th>Y</th></tr></thead><tbody><tr><td>N</td><td>5</td></tr><tr><td rowspan=0>S</td><td>6</td></tr><tr><td>7</td></tr></tbody></table>";
    expect(tableTextFromHtml(zero)).toBe("R\tY\r\nN\t5\r\nS\t6\r\n\t7\r\n");
  });
  it("a huge rowspan costs nothing: bounded by the rows and columns a sheet holds", () => {
    const start = performance.now();
    const html = "<table><tr><td rowspan=65534>x</td><td>1</td></tr>" + "<tr><td>2</td></tr>".repeat(3000) + "</table>";
    const lines = tableTextFromHtml(html)!.split("\r\n").slice(0, -1);
    expect(lines).toHaveLength(MAX_SHEET_ROWS + 1);
    expect(lines[5]).toBe("\t2");
    expect(performance.now() - start).toBeLessThan(2000);
  });
  it("leaves out script and style text, runs nothing, and keeps the words around them", async () => {
    const page = window as unknown as { ran?: number };
    page.ran = 0;
    const html =
      '<table><tr><td>10<img src="x" onerror="window.ran++"><script>window.ran++</script></td><td><style>td{color:red}</style>20</td></tr></table>';
    expect(tableTextFromHtml(html)).toBe("10\t20\r\n");
    await new Promise((done) => setTimeout(done, 50));
    expect(page.ran).toBe(0);
    expect(document.querySelector("table"), "nothing of it is on the page").toBeNull();
  });
  it("is null for no table, an empty table, or no markup", () => {
    expect(tableTextFromHtml("")).toBeNull();
    expect(tableTextFromHtml("<p>x</p>")).toBeNull();
    expect(tableTextFromHtml("<table><tr><td></td></tr></table>")).toBeNull();
  });
  it("is bounded while it is built: cells of colspan 1000 do not make a hundred million characters", () => {
    const row = "<tr>" + "<td colspan=1000>x</td>".repeat(20) + "</tr>";
    const text = tableTextFromHtml("<table>" + row.repeat(300) + "</table>")!;
    const lines = text.split("\r\n").slice(0, -1);
    // One row and one column more than a sheet holds, so the paste can still say it was cut.
    expect(lines).toHaveLength(MAX_SHEET_ROWS + 1);
    expect(Math.max(...lines.map((l) => l.split("\t").length))).toBe(MAX_SHEET_COLS + 1);
    expect(text.length).toBeLessThan(5_000_000);
  });
  it("still says the paste was cut, for a table past the sheet's rows", () => {
    const r = paste(
      { "text/html": "<table>" + "<tr><td>1</td><td>2</td></tr>".repeat(MAX_SHEET_ROWS + 5) + "</table>" },
      [0, 0],
    );
    expect(r.said).toHaveLength(1);
    expect(r.said[0].msg).toMatch(/^Pasted the first \{rows\} and \{cols\}/);
  });
  it("still says the paste was cut, for a table past the sheet's columns", () => {
    const r = paste({ "text/html": "<table><tr>" + "<td>1</td>".repeat(MAX_SHEET_COLS + 5) + "</tr></table>" }, [0, 0]);
    expect(r.said).toHaveLength(1);
    expect(r.said[0].msg).toMatch(/^Pasted the first \{rows\} and \{cols\}/);
  });
});

describe("the blocks of one cell", () => {
  const cellOf = (inner: string) => tableTextFromHtml(`<table><tr><td>${inner}</td><td>x</td></tr></table>`);
  it("keeps a line break between paragraphs, divs and list items, as for a <br>", () => {
    expect(cellOf("<p>Revenue</p><p>(EURm)</p>")).toBe('"Revenue\n(EURm)"\tx\r\n');
    expect(cellOf("<div>Rev</div><div>EUR</div>")).toBe('"Rev\nEUR"\tx\r\n');
    expect(cellOf("<ul><li>a</li><li>b</li></ul>")).toBe('"a\nb"\tx\r\n');
    expect(cellOf("<table><tr><td>Rev</td><td>EUR</td></tr></table>")).toBe('"Rev\nEUR"\tx\r\n');
    expect(cellOf("Rev<br>EUR")).toBe('"Rev\nEUR"\tx\r\n');
  });
  it("puts none at the start or the end, and one between neighbours", () => {
    expect(cellOf("<p>Revenue</p>")).toBe("Revenue\tx\r\n");
    expect(cellOf("<div><p>a</p></div><div><p>b</p></div>")).toBe('"a\nb"\tx\r\n');
    expect(cellOf("\n  <p> a </p>\n  <p> b </p>\n")).toBe('"a\nb"\tx\r\n');
  });
  it("reads a number in one block as a number", () => {
    expect(cellOf("<p>1,5</p>")).toBe("1,5\tx\r\n");
    expect(cellOf("<div> 42 </div>")).toBe("42\tx\r\n");
  });
});

describe("a layout table around the data table", () => {
  const data = "<table><tr><td>A</td><td>B</td></tr><tr><td>1</td><td>2</td></tr></table>";
  it("gives way to the table it holds", () => {
    expect(tableTextFromHtml(`<table><tr><td>${data}</td></tr></table>`)).toBe("A\tB\r\n1\t2\r\n");
    expect(
      tableTextFromHtml(
        `<table><tbody><tr><td><div>${`<table><tr><td>${data}</td></tr></table>`}</div></td></tr></tbody></table>`,
      ),
    ).toBe("A\tB\r\n1\t2\r\n");
  });
  it("keeps a real table whose cell holds a small table", () => {
    expect(tableTextFromHtml(`<table><tr><td>${data}</td><td>x</td></tr></table>`)).toContain("\tx\r\n");
  });
  it("stops at a one-cell table that holds no table, and is bounded", () => {
    expect(tableTextFromHtml("<table><tr><td>only</td></tr></table>")).toBe("only\r\n");
    let html = "<table><tr><td>deep</td></tr></table>";
    for (let i = 0; i < 100; i++) html = `<table><tr><td>${html}</td></tr></table>`;
    expect(tableTextFromHtml(html)).not.toBeNull();
  });
});

it("a private-use character of an icon font stays in its cell", () => {
  expect(tableTextFromHtml("<table><tr><td>a\uE000b</td><td>c</td></tr></table>")).toBe("a\uE000b\tc\r\n");
});

describe("a line break of the HTML's own source is a space, as a browser shows it", () => {
  const cellOf = (inner: string) => tableTextFromHtml(`<table><tr><td>${inner}</td><td>x</td></tr></table>`);
  it.each([
    ["North\n            America", "North America\tx\r\n"],
    ["<p><span>Revenue from new\r\n  customers</span></p>", "Revenue from new customers\tx\r\n"],
    ["Line1<br>\r\n    Line2", '"Line1\nLine2"\tx\r\n'],
    ["<pre>one\ntwo</pre>", '"one\ntwo"\tx\r\n'],
  ])("%j", (inner, text) => {
    expect(cellOf(inner)).toBe(text);
  });
});
