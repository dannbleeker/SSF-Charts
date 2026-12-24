// @vitest-environment jsdom
import { afterAll, describe, expect, it } from "vitest";
import { evaluateFormula } from "../src/taskpane/sheet-formula";
import { mountDatasheet } from "../src/taskpane/datasheet";
import type { SheetModel } from "../src/taskpane/sheet-model";
import { installHost, makeSlide } from "./helpers/office-host";
import { bootPane, sleep } from "./helpers/pane-boot";

afterAll(async () => {
  await sleep(250);
});
const input = (host: HTMLElement, r: number, c: number) =>
  host.querySelector<HTMLInputElement>(`input[data-row="${r}"][data-col="${c}"]`)!;
const btn = (host: HTMLElement, label: string) =>
  [...host.querySelectorAll<HTMLButtonElement>("button")].find((b) => b.textContent === label)!;
function mount(cells: string[][]) {
  const host = document.createElement("div");
  document.body.appendChild(host);
  const model: SheetModel = { cells };
  mountDatasheet(
    host,
    model,
    () => {},
    () => {},
  );
  return { host, model };
}
const value = (m: SheetModel, r: number, c: number) => evaluateFormula(m.cells, m.cells[r][c].slice(1));

/**
 * A formula names cells, and a row or column edit moves cells: the text has to follow, as it does
 * in the spreadsheet these formulas are borrowed from.
 */
describe("formulas follow + Row / + Column / - Row / - Column", () => {
  it("+ Column in front of a referenced column keeps the formula on the same cells", () => {
    const { host, model } = mount([
      ["", "A", "B", "C"],
      ["S", "10", "20", "=B2+C2"],
    ]);
    input(host, 1, 1).focus();
    btn(host, "+ Column").click();
    expect(model.cells[1][4]).toBe("=B2+D2");
    expect(value(model, 1, 4)).toBe(30);
  });
  it("+ Row above a referenced row keeps the formula on the same cells", () => {
    const { host, model } = mount([
      ["", "A", "B"],
      ["S", "10", "20"],
      ["T", "=B2+C2", ""],
    ]);
    input(host, 0, 1).focus();
    btn(host, "+ Row").click();
    expect(model.cells[3][1]).toBe("=B3+C3");
    expect(value(model, 3, 1)).toBe(30);
  });
  it("- Column of an unrelated column keeps the formula on the same cells", () => {
    const { host, model } = mount([
      ["", "A", "B", "C", "D"],
      ["S", "1", "100", "10", "=D2*2"],
    ]);
    input(host, 1, 2).focus();
    btn(host, "− Column").click();
    expect(model.cells[1][3]).toBe("=C2*2");
    expect(value(model, 1, 3)).toBe(20);
  });
  it("- Row above a referenced row moves the reference up", () => {
    const { host, model } = mount([
      ["", "A", "B"],
      ["S", "5", "6"],
      ["T", "7", "8"],
      ["U", "=B3+C3", ""],
    ]);
    input(host, 1, 1).focus();
    btn(host, "− Row").click();
    expect(model.cells[2][1]).toBe("=B2+C2");
    expect(value(model, 2, 1)).toBe(15);
  });
  it("$ anchors shift on an insert as they do in Excel", () => {
    const { host, model } = mount([
      ["", "A", "B", "C"],
      ["S", "10", "20", "=$B$2+C$2+$C2"],
    ]);
    input(host, 1, 1).focus();
    btn(host, "+ Column").click();
    expect(model.cells[1][4]).toBe("=$B$2+D$2+$D2");
  });
  it("a range grows when a column is inserted inside it, and shrinks when one is removed", () => {
    const { host, model } = mount([
      ["", "A", "B", "C", "D"],
      ["S", "1", "2", "4", "=SUM(B2:D2)"],
    ]);
    input(host, 1, 1).focus();
    btn(host, "+ Column").click(); // new column 2, between B and C
    expect(model.cells[1][5]).toBe("=SUM(B2:E2)");
    expect(value(model, 1, 5)).toBe(7);
    input(host, 1, 2).focus();
    btn(host, "− Column").click(); // the new blank column goes again
    expect(model.cells[1][4]).toBe("=SUM(B2:D2)");
  });
  it("a reference to a removed column becomes #REF!, which evaluates to nothing", () => {
    const { host, model } = mount([
      ["", "A", "B", "C"],
      ["S", "1", "100", "=B2+C2"],
    ]);
    input(host, 1, 2).focus();
    btn(host, "− Column").click(); // removes B (the 100)
    expect(model.cells[1][2]).toContain("#REF!");
    expect(value(model, 1, 2)).toBeNull();
  });
  it("a range loses only the removed end, and is #REF! when nothing of it is left", () => {
    const { host, model } = mount([
      ["", "A", "B", "C", "D"],
      ["S", "1", "2", "4", "=SUM(B2:C2)+SUM(D2:D2)"],
    ]);
    input(host, 1, 2).focus();
    btn(host, "− Column").click(); // removes C
    expect(model.cells[1][3]).toBe("=SUM(B2:B2)+SUM(C2:C2)");
  });
  it("a function name that ends in digits is not a reference", () => {
    const { host, model } = mount([
      ["", "A", "B"],
      ["S", "1", "=LOG10(A2)"],
    ]);
    input(host, 1, 1).focus();
    btn(host, "+ Column").click();
    expect(model.cells[1][3]).toBe("=LOG10(A2)");
  });
});

describe("the formula rewrite is part of the structure change's one undo step", () => {
  it("Ctrl+Z after + Column puts the cells AND the formula text back together", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const cell = (r: number, c: number) =>
      document.querySelector<HTMLInputElement>(`#datasheet input[data-row="${r}"][data-col="${c}"]`)!;
    const last = cell(1, 1).closest("tr")!.querySelectorAll("input").length - 1;
    const f = cell(1, last);
    f.value = "=B2+C2";
    f.dispatchEvent(new Event("input", { bubbles: true }));
    cell(0, 1).focus();
    [...document.querySelectorAll<HTMLButtonElement>("#datasheet button")]
      .find((b) => b.textContent === "+ Column")!
      .click();
    expect(cell(1, last + 1).value).toBe("=B2+D2");
    document.dispatchEvent(new KeyboardEvent("keydown", { key: "z", ctrlKey: true, bubbles: true, cancelable: true }));
    expect(cell(1, last).value).toBe("=B2+C2");
    expect(cell(1, last + 1)).toBeNull();
  });
});

describe("a range with nothing left", () => {
  it("is #REF!", () => {
    const { host, model } = mount([
      ["", "A", "B", "C"],
      ["S", "1", "2", "=SUM(B2:B2)+C2"],
    ]);
    input(host, 1, 1).focus();
    btn(host, "− Column").click();
    expect(model.cells[1][2]).toBe("=SUM(#REF!)+B2");
    expect(value(model, 1, 2)).toBeNull();
  });
});
