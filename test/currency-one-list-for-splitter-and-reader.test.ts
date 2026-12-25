// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { mountDatasheet } from "../src/taskpane/datasheet";
import { sheetToData, type SheetModel } from "../src/taskpane/sheet-model";
import { parseClipboardBlock } from "../src/taskpane/clipboard-grid";
import { readNumberText } from "../src/taskpane/cell-number";
import { ANY_CASE_WORDS, AS_WRITTEN_WORDS } from "../src/taskpane/currency-codes";

/**
 * The clipboard splitter and the number reader each had a list of currency words, and they had drifted: "99,00 zł" split as one
 * value and read as a gap, "1 234,50 Kč" was cut at its comma. One list now (`currency-codes.ts`), read in any case by both.
 */
const SPACES = [" ", " ", " ", " "];
function pasteValues(text: string): { values: (number | null)[]; cols: number; said: string[] } {
  const host = document.createElement("div");
  const model: SheetModel = {
    cells: [
      ["", "A"],
      ["S1", ""],
      ["S2", ""],
    ],
  };
  const said: string[] = [];
  mountDatasheet(
    host,
    model,
    () => {},
    () => {},
    (m) => said.push(m),
  );
  const e = new Event("paste", { cancelable: true }) as ClipboardEvent;
  Object.defineProperty(e, "clipboardData", { value: { getData: (t: string) => (t === "text/plain" ? text : "") } });
  host.querySelector<HTMLInputElement>('input[data-row="1"][data-col="1"]')!.dispatchEvent(e);
  const data = sheetToData(model);
  return { values: data.series.flatMap((s) => s.values), cols: model.cells[0].length, said };
}

describe("one list of currency words", () => {
  it("a Polish and a Czech block land as numbers in one column", () => {
    expect(pasteValues("99,00 zł\r\n12,00 zł\r\n")).toMatchObject({ values: [99, 12], cols: 2 });
    expect(pasteValues("zł 99,00\r\nzł 12,00\r\n")).toMatchObject({ values: [99, 12], cols: 2 });
    for (const sp of SPACES) {
      const r = pasteValues(`1${sp}234,50 Kč\r\n99,00 Kč\r\n`);
      expect(r, JSON.stringify(sp)).toMatchObject({ values: [1234.5, 99], cols: 2 });
    }
  });
  it("every word of the list splits as one value and reads as a number, in any case", () => {
    // The words that are nothing else read in any case; the short ones that are also a unit or a code only as written.
    for (const word of [...ANY_CASE_WORDS, ...AS_WRITTEN_WORDS])
      for (const w of ANY_CASE_WORDS.includes(word) ? [word, word.toUpperCase(), word.toLowerCase()] : [word]) {
        expect(parseClipboardBlock(`12,50 ${w}\r\n7,5 ${w}\r\n`).grid[0], w).toHaveLength(1);
        expect(readNumberText(`12,50 ${w}`)?.core, w).toBe("12,50");
        expect(readNumberText(`${w} 12,50`)?.core, `${w} first`).toBe("12,50");
      }
  });
  it("what the runtime prints for a country's own currency reads", () => {
    const cases: [string, string][] = [
      ["pl-PL", "PLN"],
      ["cs-CZ", "CZK"],
      ["hu-HU", "HUF"],
      ["bg-BG", "BGN"],
      ["mk-MK", "MKD"],
      ["be-BY", "BYN"],
      ["es-PE", "PEN"],
      ["es-BO", "BOB"],
      ["sw-KE", "KES"],
      ["ar-SA", "SAR"],
      ["ar-MA", "MAD"],
      ["fa-IR", "IRR"],
      ["ne-NP", "NPR"],
      ["si-LK", "LKR"],
      ["uz-Latn-UZ", "UZS"],
      ["uz-Cyrl-UZ", "UZS"],
      ["ar-JO", "JOD"],
      ["ar-KW", "KWD"],
      ["ar-LB", "LBP"],
      ["ar-IQ", "IQD"],
      ["ar-QA", "QAR"],
      ["ar-BH", "BHD"],
      ["ar-OM", "OMR"],
      ["ar-LY", "LYD"],
      ["ar-SY", "SYP"],
      ["ar-YE", "YER"],
      ["sw-TZ", "TZS"],
      ["sw-UG", "UGX"],
      ["en-MV", "MVR"],
      ["es-PA", "PAB"],
      ["dz-BT", "BTN"],
    ];
    for (const [loc, cur] of cases)
      for (const v of [1234.5, -1234.5]) {
        const text = new Intl.NumberFormat(loc, { style: "currency", currency: cur }).format(v);
        expect(readNumberText(text)?.sign, `${loc} ${JSON.stringify(text)}`).toBe(v < 0 ? -1 : 1);
      }
  });
  it("words that are also a unit or a label stay words", () => {
    for (const text of ["R 8", "5 K", "Q 5", "12,5 km", "Week 1,5"]) expect(readNumberText(text), text).toBeNull();
    expect(parseClipboardBlock("Week 1,5\r\nJan 5,3\r\n").grid[0]).toHaveLength(2);
  });
});
