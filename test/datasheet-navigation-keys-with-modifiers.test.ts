// @vitest-environment jsdom
import { afterEach, describe, expect, it } from "vitest";
import { mountDatasheet } from "../src/taskpane/datasheet";

/** Shift+Enter goes up as in Excel; Ctrl, Alt, Meta or Shift with an arrow is the input's own (caret and selection). */
const sheet = () => ({
  cells: [
    ["", "A", "B"],
    ["S1", "1", "2"],
    ["S2", "3", "4"],
  ],
});
const cell = (host: HTMLElement, r: number, c: number) =>
  host.querySelector<HTMLInputElement>(`input[data-row="${r}"][data-col="${c}"]`)!;
function press(init: KeyboardEventInit, from = [1, 1]) {
  const host = document.createElement("div");
  document.body.appendChild(host);
  mountDatasheet(host, sheet(), () => {});
  const start = cell(host, from[0], from[1]);
  start.focus();
  const e = new KeyboardEvent("keydown", { ...init, bubbles: true, cancelable: true });
  start.dispatchEvent(e);
  const at = document.activeElement as HTMLInputElement;
  return { at: [Number(at.dataset.row), Number(at.dataset.col)], prevented: e.defaultPrevented };
}
afterEach(() => {
  document.body.innerHTML = "";
});

describe("navigation keys with a modifier", () => {
  it("Shift+Enter goes up, and stays at the top", () => {
    expect(press({ key: "Enter", shiftKey: true }, [2, 1]).at).toEqual([1, 1]);
    expect(press({ key: "Enter", shiftKey: true }, [0, 1]).at).toEqual([0, 1]);
  });
  it("plain Enter still goes down", () => {
    expect(press({ key: "Enter" }).at).toEqual([2, 1]);
  });
  it("Ctrl, Alt or Meta with Enter or an arrow, and Shift with an arrow, are left to the input", () => {
    for (const mod of ["ctrlKey", "altKey", "metaKey"] as const)
      for (const key of ["Enter", "ArrowDown", "ArrowUp"]) {
        const r = press({ key, [mod]: true }, [1, 1]);
        expect(r, `${mod} ${key}`).toEqual({ at: [1, 1], prevented: false });
      }
    for (const key of ["ArrowDown", "ArrowUp", "ArrowRight", "ArrowLeft"])
      expect(press({ key, shiftKey: true }), `shift ${key}`).toEqual({ at: [1, 1], prevented: false });
  });
  it("a plain arrow at the text boundary still moves", () => {
    const input = press({ key: "ArrowDown" }, [1, 1]);
    expect(input.at).toEqual([2, 1]);
  });
});
