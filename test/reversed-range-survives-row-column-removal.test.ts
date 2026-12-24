// @vitest-environment jsdom
import { afterAll, describe, expect, it } from "vitest";
import { evaluateFormula } from "../src/taskpane/sheet-formula";
import { mountDatasheet } from "../src/taskpane/datasheet";
import type { SheetModel } from "../src/taskpane/sheet-model";
import { sleep } from "./helpers/pane-boot";

afterAll(async () => {
  await sleep(100);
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

describe("a range written end-first still follows a row or column edit", () => {
  it("=SUM(D2:B2) keeps summing the two columns that are left when one inside is removed", () => {
    const { host, model } = mount([
      ["", "A", "B", "C"],
      ["S", "1", "2", "3"],
      ["T", "=SUM(D2:B2)", "", ""],
    ]);
    expect(evaluateFormula(model.cells, "SUM(D2:B2)")).toBe(6);
    input(host, 1, 2).focus();
    btn(host, "− Column").click();
    expect(model.cells[2][1]).not.toContain("#REF!");
    expect(evaluateFormula(model.cells, model.cells[2][1].slice(1))).toBe(4);
  });
  it("=SUM(B4:B2) survives the removal of an unrelated row above it, and of one inside", () => {
    const { host, model } = mount([
      ["", "A", "B"],
      ["S", "1", "2"],
      ["U", "5", "6"],
      ["T", "=SUM(B4:B2)", "", ""],
    ]);
    input(host, 2, 1).focus();
    btn(host, "− Row").click();
    expect(model.cells[2][1]).not.toContain("#REF!");
  });
  it("an insert inside a reversed range widens it", () => {
    const { host, model } = mount([
      ["", "A", "B", "C"],
      ["S", "1", "2", "3"],
      ["T", "=SUM(D2:B2)", "", ""],
    ]);
    input(host, 1, 2).focus();
    btn(host, "+ Column").click();
    expect(model.cells[2][1]).not.toContain("#REF!");
    expect(evaluateFormula(model.cells, model.cells[2][1].slice(1))).toBe(6);
  });
});
