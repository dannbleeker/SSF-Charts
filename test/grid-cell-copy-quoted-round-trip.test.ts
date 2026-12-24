// @vitest-environment jsdom
import { afterAll, describe, expect, it } from "vitest";
import { mountDatasheet } from "../src/taskpane/datasheet";
import type { SheetModel } from "../src/taskpane/sheet-model";
import { showBreaks } from "../src/taskpane/line-breaks";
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

/** What the clipboard got when `[from, to)` of `el` was copied, or null when the browser's own copy ran. */
function takeOut(el: HTMLInputElement, from = 0, to = el.value.length): string | null {
  el.focus();
  el.setSelectionRange(from, to);
  let data: string | null = null;
  const ev = new Event("copy", { cancelable: true, bubbles: true }) as ClipboardEvent;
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

const TEXTS = ["Revenue\n(EURm)", "Revenue\r\n(EURm)", 'Say "hi"\nthere', "a\tb", "A⁠↵B\nC", "x⁠⁠y\nz"];
const settled = (t: string) => t.replace(/\r\n|\r/g, "\n");

describe("a grid cell holding a line break is copied as ONE quoted cell", () => {
  for (const text of TEXTS) {
    it(`round-trips ${JSON.stringify(text)} into another grid cell and into a text box`, async () => {
      const { host, model } = mount([
        ["", text, "B"],
        ["S", "1", "2"],
        ["T", "3", "4"],
      ]);
      const out = takeOut(cellAt(host, 0, 1));
      expect(out, "the copy was left to the browser").not.toBeNull();
      expect(out!.startsWith('"') && out!.endsWith('"'), "a cell with a break must travel quoted").toBe(true);

      pasteIn(cellAt(host, 0, 2), out!);
      expect(model.cells[0][2]).toBe(settled(text));
      expect(model.cells.length, "the break was read as a row break").toBe(3);
      expect(model.cells[1][2], "the second line landed on the series below").toBe("2");

      installHost([makeSlide("s1")]);
      await bootPane();
      const title = $<HTMLInputElement>("chart-title");
      pasteIn(title, out!);
      expect(title.value, "quotes pasted as text").toBe(showBreaks(settled(text)));
    });
  }
  it("a box paste of the quoted cell keeps its break as the stand-in", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const title = $<HTMLInputElement>("chart-title");
    pasteIn(title, '"Revenue\n(EURm)"\r\n');
    expect(title.value).toBe("Revenue↵(EURm)");
  });
});

describe("a partial selection copies the literal text the user sees, minus the invisible joiner", () => {
  const ARROW_CELL = "A↵B"; // a literal arrow: shown as A, joiner, arrow, B
  it("the arrow behind a joiner copies as an arrow, not a line break", () => {
    const { host } = mount([
      ["", ARROW_CELL],
      ["S", "1"],
    ]);
    const el = cellAt(host, 0, 1);
    expect(el.value).toBe("A⁠↵B");
    expect(takeOut(el, 2, 3)).toBe("↵");
    expect(takeOut(el, 1, 3)).toBe("↵");
  });
  it("a lone joiner copies as nothing", () => {
    const { host } = mount([
      ["", ARROW_CELL],
      ["S", "1"],
    ]);
    expect(takeOut(cellAt(host, 0, 1), 1, 2)).toBe("");
  });
  it("a real break still copies as a break when only it is selected", () => {
    const { host } = mount([
      ["", "A\nB"],
      ["S", "1"],
    ]);
    expect(takeOut(cellAt(host, 0, 1), 1, 2)).toBe('"\n"');
  });
});
