// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { mountDatasheet, type SheetModel } from "../src/taskpane/datasheet";

/**
 * A clipboard with `text/html` and no `text/plain` pasted nothing, and said nothing (nit 6). It says so now.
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
  for (const [what, html] of [
    ["a table", "<table><tr><td>10</td><td>20</td></tr></table>"],
    ["words", "<p>just <b>words</b></p>"],
  ])
    it(`says that nothing was pasted when the HTML holds ${what}`, () => {
      const before = JSON.stringify(sheet().cells);
      const r = paste({ "text/html": html });
      expect(JSON.stringify(r.cells)).toBe(before);
      expect(r.prevented, "the browser's own paste would have run on top").toBe(true);
      expect(r.said).toHaveLength(1);
      expect(r.said[0].msg).toMatch(/^Nothing was pasted — the clipboard holds no plain text/);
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
