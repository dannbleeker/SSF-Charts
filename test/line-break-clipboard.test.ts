// @vitest-environment jsdom
import { afterAll, describe, expect, it } from "vitest";
import { mountDatasheet } from "../src/taskpane/datasheet";
import type { SheetModel } from "../src/taskpane/sheet-model";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

afterAll(async () => {
  await sleep(250);
});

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
const cellAt = (host: HTMLElement, r: number, c: number) =>
  host.querySelector<HTMLInputElement>(`input[data-row="${r}"][data-col="${c}"]`)!;

/** What the clipboard got when the user copied or cut the whole of `el`, or null when the browser's own copy ran. */
function takeOut(el: HTMLInputElement, type: "copy" | "cut"): string | null {
  el.focus();
  el.setSelectionRange(0, el.value.length);
  let data: string | null = null;
  const ev = new Event(type, { cancelable: true, bubbles: true }) as ClipboardEvent;
  Object.defineProperty(ev, "clipboardData", { value: { setData: (_t: string, v: string) => (data = v) } });
  el.dispatchEvent(ev);
  return ev.defaultPrevented ? data : null;
}
function pasteIn(el: HTMLInputElement, text: string): void {
  el.focus();
  el.setSelectionRange(0, el.value.length);
  const ev = new Event("paste", { cancelable: true, bubbles: true }) as ClipboardEvent;
  Object.defineProperty(ev, "clipboardData", { value: { getData: () => text } });
  el.dispatchEvent(ev);
}

describe("copying out of a grid cell hands over the cell's text, not the stand-ins the input shows", () => {
  it("an Alt+Enter break copies as one quoted cell", () => {
    const { host } = mount([
      ["", "Revenue\n(EURm)"],
      ["S", "1"],
    ]);
    expect(cellAt(host, 0, 1).value).toContain("↵");
    expect(takeOut(cellAt(host, 0, 1), "copy")).toBe('"Revenue\n(EURm)"');
  });
  it("a literal arrow copies without the invisible word joiner", () => {
    const { host } = mount([
      ["", "A↵B"],
      ["S", "1"],
    ]);
    expect(takeOut(cellAt(host, 0, 1), "copy")).toBe("A↵B");
  });
  it("cut leaves a cell that may not be typed in, and still copies it", () => {
    const { host } = mount([
      ['Screen 5"', "A"],
      ["S", "1"],
    ]);
    expect(takeOut(cellAt(host, 0, 0), "cut")).toBe('"Screen 5"""');
    expect(cellAt(host, 0, 0).value).toBe('Screen 5"');
  });

  it("cut writes the same text and empties the cell in the model", () => {
    const { host, model } = mount([
      ["", "Revenue\n(EURm)"],
      ["S", "1"],
    ]);
    expect(takeOut(cellAt(host, 0, 1), "cut")).toBe('"Revenue\n(EURm)"');
    expect(model.cells[0][1]).toBe("");
  });
  it("a selection with no stand-in is left to the browser", () => {
    const { host } = mount([
      ["", "Plain"],
      ["S", "1"],
    ]);
    expect(takeOut(cellAt(host, 1, 1), "copy")).toBeNull();
  });
});

describe("the single-line boxes that show breaks copy and paste them the same way", () => {
  it("the chart title copies its break as a newline and takes a pasted newline as a break", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const title = $<HTMLInputElement>("chart-title");
    title.value = "Q1↵Revenue";
    expect(takeOut(title, "copy")).toBe("Q1\nRevenue");
    pasteIn(title, "Line one\nLine two\r\n");
    expect(title.value).toBe("Line one↵Line two");
  });
});
