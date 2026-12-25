import { describe, expect, it } from "vitest";
import { fromEuropeanNumber, readNumberText } from "../src/taskpane/cell-number";
import { parseClipboardBlock } from "../src/taskpane/clipboard-grid";

/**
 * The currency words read too much: "RS-232" read as -232, "10 ft" as 10, "Rm 101" as 101. A word that is nothing else is read in
 * any case; a short one that is also a unit, a part code or a word is read only as written in the list; and a letter word with no
 * point and a hyphen and a digit straight after it is a part code, not a minus.
 */
const read = (s: string): number | null => {
  const d = readNumberText(s);
  return d ? Number(d.core) * d.sign : null;
};
const oneCell = (s: string): boolean => parseClipboardBlock(`${s}\r\n${s}\r\n`).grid[0].length === 1;

describe("currency words: what reads and what stays text", () => {
  const stayText = [
    "RS-232",
    "FR-4",
    "RM-101",
    "BS-5839",
    "KC-135",
    "10 ft",
    "12 kn",
    "3 BR",
    "Rm 101",
    "rm 101",
    "Fr-4",
    "Ft-5",
  ];
  const reads: [string, number][] = [
    ["kr-5", -5],
    ["kr -5", -5],
    ["KR 5", 5],
    ["Fr. 5", 5],
    ["Fr.-5.00", -5],
    ["CHF-5.00", -5],
    ["R$-5", -5],
    ["-5 kr", -5],
    ["zł -5", -5],
    ["ZŁ 5", 5],
    ["RM 5", 5],
    ["Ft 5", 5],
    ["Rs 5", 5],
  ];
  for (const s of stayText) it(`"${s}" stays text`, () => expect(read(s)).toBeNull());
  for (const [s, n] of reads) it(`"${s}" reads ${n}`, () => expect(read(s)).toBe(n));
  it("a decimal comma behind a unit-like word is not rewritten", () => {
    expect(fromEuropeanNumber("Rm 1,5")).toBe("Rm 1,5");
    expect(fromEuropeanNumber("RM 1,5")).toBe("RM 1.5");
    expect(fromEuropeanNumber("zł 1,5")).toBe("zł 1.5");
  });
  it("the splitter agrees", () => {
    expect(oneCell("Rm 1,5")).toBe(false);
    expect(oneCell("RM 1,5")).toBe(true);
    expect(oneCell("RM-1,5")).toBe(false);
    expect(oneCell("kr-1,5")).toBe(true);
  });
});
