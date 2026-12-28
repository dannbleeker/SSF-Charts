// @vitest-environment jsdom
import { afterEach, describe, expect, it } from "vitest";
import { evaluateFormula, isFormulaText } from "../src/taskpane/sheet-formula";
import { mountDatasheet } from "../src/taskpane/datasheet";
import type { SheetModel } from "../src/taskpane/sheet-model";

// The evaluator trims a cell, so " =C2*2" IS a formula; the shift of a row or column edit and the transpose tested the
// untrimmed text, left it where it was, and it then read the wrong cell.
const btn = (host: HTMLElement, label: string) =>
  [...host.querySelectorAll<HTMLButtonElement>("button")].find((b) => b.textContent === label)!;
function mount(cells: string[][]) {
  const host = document.createElement("div");
  document.body.appendChild(host);
  // A transpose hands the grid a new model, which only onChange reports.
  const held = { model: { cells } as SheetModel };
  mountDatasheet(
    host,
    held.model,
    (m) => (held.model = m),
    () => {},
  );
  return { host, model: () => held.model };
}
afterEach(() => {
  document.body.innerHTML = "";
});
const grid = () => [
  ["", "a", "b", "=C2 label"],
  ["=B1 name", "4", "5", " =C2*2"],
];
const valueOf = (m: SheetModel, r: number, c: number) => evaluateFormula(m.cells, m.cells[r][c].trim().slice(1));

describe("a formula with a leading space moves with the cells it names", () => {
  it("isFormulaText agrees with the evaluator", () => {
    expect(isFormulaText(" =B2*2")).toBe(true);
    expect(isFormulaText("=B2")).toBe(true);
    expect(isFormulaText("'=B2")).toBe(false);
    expect(isFormulaText("B2")).toBe(false);
  });

  it("+ Column in front of the cell it names", () => {
    const { host, model } = mount(grid());
    btn(host, "+ Column").click(); // after column 1: C is D now
    expect(model().cells[1][4].trim()).toBe("=D2*2");
    expect(valueOf(model(), 1, 4)).toBe(10);
  });

  it("− Column of the cell before the one it names", () => {
    const { host, model } = mount(grid());
    btn(host, "− Column").click(); // column 1: C is B now
    expect(model().cells[1][2].trim()).toBe("=B2*2");
    expect(valueOf(model(), 1, 2)).toBe(10);
  });

  // The evaluator reads a formula without its spaces; the shift saw two cells beside a colon, and one of them was gone.
  it.each(["=SUM(B2 : B4)", "=SUM(B2: B4)", "=SUM(B2 :B4)", "=SUM(B4 : B2)", "=SUM(B2:B4)"])(
    "− Row on an end of the range %s",
    (formula) => {
      const { host, model } = mount([
        ["", "a", "b"],
        ["x", "1", ""],
        ["y", "2", ""],
        ["z", "3", formula],
        ["w", "9", formula],
      ]);
      const cell = host.querySelectorAll<HTMLInputElement>("tr")[3].querySelectorAll("input")[1];
      cell.focus();
      btn(host, "− Row").click();
      expect(model().cells).toHaveLength(4);
      expect(valueOf(model(), 3, 2)).toBe(3);
    },
  );

  it("⇄ Transpose", () => {
    const { host, model } = mount(grid());
    btn(host, "⇄ Transpose").click();
    expect(model().cells[3][1].trim()).toBe("=B3*2");
    expect(valueOf(model(), 3, 1)).toBe(10);
  });

  it("a label that begins with = is text and is never rewritten", () => {
    const { host, model } = mount(grid());
    btn(host, "+ Column").click();
    expect(model().cells[0][4]).toBe("=C2 label");
    expect(model().cells[1][0]).toBe("=B1 name");
    btn(host, "⇄ Transpose").click();
    expect(model().cells[4][0]).toBe("=C2 label");
    expect(model().cells[0][1]).toBe("=B1 name");
  });
});
