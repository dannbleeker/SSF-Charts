// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { mountDatasheet } from "../src/taskpane/datasheet";
import type { SheetModel } from "../src/taskpane/sheet-model";

const cell = (host: HTMLElement, r: number, c: number) =>
  host.querySelector<HTMLInputElement>(`input[data-row="${r}"][data-col="${c}"]`)!;
function paste(el: HTMLInputElement, text: string) {
  const ev = new Event("paste", { bubbles: true, cancelable: true }) as any;
  ev.clipboardData = { getData: () => text };
  el.dispatchEvent(ev);
  return ev as Event;
}
const mk = (cells: string[][]) => {
  const host = document.createElement("div");
  document.body.appendChild(host);
  let model: SheetModel = { cells };
  mountDatasheet(host, model, (m) => (model = m));
  return {
    host,
    get model() {
      return model;
    },
  };
};

describe("a European paste converts data cells only", () => {
  it("leaves the header row (category labels) as pasted", () => {
    const m = mk([
      ["", "A", "B"],
      ["S", "1", "2"],
    ]);
    paste(cell(m.host, 0, 0), "\t0,5\t1,5\r\nS\t1.234,5\t987,5\r\n");
    expect(m.model.cells[0].slice(1)).toEqual(["0,5", "1,5"]);
    expect(m.model.cells[1].slice(1)).toEqual(["1234.5", "987.5"]);
  });
  it("leaves a series name that looks like a number as typed", () => {
    const m = mk([
      ["", "A", "B"],
      ["S", "1", "2"],
    ]);
    paste(cell(m.host, 1, 0), "1.000\t1.234,5\t2,5\r\n");
    expect(m.model.cells[1]).toEqual(["1.000", "1234.5", "2.5"]);
  });
  it("a label cell's own comma does not vote a US-style block European", () => {
    const m = mk([
      ["", "A", "B"],
      ["S", "1", "2"],
    ]);
    paste(cell(m.host, 0, 0), "\t1,5\t2,5\r\nS\t1.234\t2.000\r\n");
    expect(m.model.cells[1].slice(1)).toEqual(["1.234", "2.000"]);
  });
});
