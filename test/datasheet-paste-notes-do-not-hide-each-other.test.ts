// @vitest-environment jsdom
import { afterEach, describe, expect, it } from "vitest";
import { mountDatasheet } from "../src/taskpane/datasheet";
import { setCellBudgetForTest } from "../src/taskpane/sheet-budget";
import type { SheetModel } from "../src/taskpane/sheet-model";

/**
 * The note line holds one note and a later one replaces an earlier. A paste that said its notes one after another hid the
 * first: "the rest of the block was left out" went under "rewrote 1 cell". They are one note now, data left out first.
 */
const base = () => [
  ["", "A", "B"],
  ["S1", "1", "2"],
  ["S2", "3", "4"],
];
function paste(text: string) {
  const host = document.createElement("div");
  document.body.appendChild(host);
  const model: SheetModel = { cells: base() };
  const said: string[] = [];
  mountDatasheet(
    host,
    model,
    () => {},
    () => {},
    (msg, params) => said.push(params ? `${msg} ${JSON.stringify(params)}` : msg),
  );
  const ev = new Event("paste", { bubbles: true, cancelable: true }) as Event & { clipboardData: unknown };
  ev.clipboardData = { getData: (t: string) => (t === "text/plain" ? text : "") };
  host.querySelector<HTMLInputElement>('input[data-row="1"][data-col="1"]')!.dispatchEvent(ev);
  return said;
}
afterEach(() => {
  document.body.innerHTML = "";
  setCellBudgetForTest();
});

describe("a paste that has more than one thing to say", () => {
  it("a cut block and an unreadable formula: both are said, the cut first", () => {
    setCellBudgetForTest(12);
    const rows = Array.from({ length: 6 }, (_, r) => (r ? "7\t7\t7\t7" : "=ROUND(B2)\t7\t7\t7")).join("\n");
    const said = paste(rows);
    expect(said).toHaveLength(1);
    expect(said[0]).toMatch(/^Pasted the first .*the rest of the block was left out\. 1 formula gave no number/);
  });
  it("a cut block and cells read as European numbers: the cut is not hidden", () => {
    setCellBudgetForTest(12);
    const rows = Array.from({ length: 6 }, (_, r) => (r ? "7\t7\t7\t7" : "1.234,5\t7\t7\t7")).join("\n");
    const said = paste(rows);
    expect(said).toHaveLength(1);
    expect(said[0]).toMatch(/left out\. Read as European numbers/);
  });
  it("one thing to say is said as its own catalogue key, as before", () => {
    expect(paste("=ROUND(B2)\t5\r\n")[0]).toMatch(/^1 formula gave no number, so its cell counts as empty/);
  });
});

describe("which notes end at the next edit", () => {
  function pasteWithFlag(text: string) {
    const host = document.createElement("div");
    document.body.appendChild(host);
    const flags: (boolean | undefined)[] = [];
    mountDatasheet(
      host,
      { cells: base() },
      () => {},
      () => {},
      (_msg, _params, untilEdit) => flags.push(untilEdit),
    );
    const ev = new Event("paste", { bubbles: true, cancelable: true }) as Event & { clipboardData: unknown };
    ev.clipboardData = { getData: (t: string) => (t === "text/plain" ? text : "") };
    host.querySelector<HTMLInputElement>('input[data-row="1"][data-col="1"]')!.dispatchEvent(ev);
    return flags;
  }
  it("a formula note alone does; joined with a cut it does not, so that the cut stays", () => {
    expect(pasteWithFlag("=ROUND(B2)\t5\r\n")).toEqual([true]);
    setCellBudgetForTest(12);
    const rows = Array.from({ length: 6 }, (_, r) => (r ? "7\t7\t7\t7" : "=ROUND(B2)\t7\t7\t7")).join("\n");
    expect(pasteWithFlag(rows)).toEqual([undefined]);
  });
});
