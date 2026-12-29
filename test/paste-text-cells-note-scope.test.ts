// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

const cell = (r: number, c: number) =>
  document.querySelector<HTMLInputElement>(`#datasheet input[data-row="${r}"][data-col="${c}"]`)!;
const paste = (r: number, c: number, text: string) => {
  const ev = new Event("paste", { bubbles: true, cancelable: true }) as Event & { clipboardData: unknown };
  ev.clipboardData = { getData: () => text };
  cell(r, c).dispatchEvent(ev);
};
const type = (r: number, c: number, v: string) => {
  cell(r, c).value = v;
  cell(r, c).dispatchEvent(new Event("input", { bubbles: true }));
};
const key = (k: string) =>
  document.dispatchEvent(new KeyboardEvent("keydown", { key: k, ctrlKey: true, bubbles: true, cancelable: true }));
const note = () => $("host-note").textContent ?? "";
const boot = async () => {
  installHost([makeSlide("s1")]);
  await bootPane();
};
const SAID = " no number (text";

describe("the text-cells note ends with its cells", () => {
  it("at the next edit: a number typed into the cell", async () => {
    await boot();
    paste(1, 1, "10\tn/a\r\n");
    expect(note()).toContain(SAID);
    type(1, 2, "5");
    expect(note()).not.toContain(SAID);
  });
  it("at undo", async () => {
    await boot();
    paste(1, 1, "10\tn/a\r\n");
    expect(note()).toContain(SAID);
    key("z");
    await sleep(60);
    expect(note()).not.toContain(SAID);
  });
  it("at a clean paste over it", async () => {
    await boot();
    paste(1, 1, "10\tn/a\r\n");
    paste(1, 1, "10\t20\r\n");
    expect(note()).not.toContain(SAID);
  });
  it("joined with a rewrite, the whole note stays through an edit", async () => {
    await boot();
    paste(1, 1, "12,5\tn/a\t3,5\r\n");
    type(1, 4, "5");
    expect(note()).toContain("Read as European numbers");
  });
});

describe("a gap is said whichever way the value came in", () => {
  const leave = (r: number, c: number) => cell(r, c).dispatchEvent(new Event("change", { bubbles: true }));
  it("typed into a value cell, on leaving it", async () => {
    await boot();
    type(1, 1, "5. marts 2026");
    expect(note()).not.toContain(SAID);
    leave(1, 1);
    expect(note()).toContain(SAID);
    type(1, 1, "5");
    leave(1, 1);
    expect(note()).not.toContain(SAID);
  });
  it("pasted into one cell by the pane itself", async () => {
    await boot();
    paste(1, 1, '"n/a↵x"');
    expect(note()).toContain(SAID);
  });
  it("CONTROL: not for a name, a blank or a number", async () => {
    await boot();
    for (const [r, c, v] of [
      [0, 1, "Start"],
      [1, 0, "Sales"],
      [1, 1, ""],
      [1, 2, "7"],
    ] as const) {
      type(r, c, v);
      leave(r, c);
      expect(note(), v).not.toContain(SAID);
    }
  });
});

describe("only the cells the paste wrote are counted", () => {
  it("a ragged paste does not count the text that stood in its unwritten corner", async () => {
    await boot();
    type(2, 2, "old text");
    paste(1, 1, "10\t20\r\n5\r\n");
    expect(note()).not.toContain(SAID);
  });
  it("the 100%= and X extent rows are not counted, as sheetToData does not", async () => {
    await boot();
    type(2, 0, "100%=");
    type(3, 0, "X extent");
    paste(2, 1, "x\ty\r\nx\ty\r\n");
    expect(note()).not.toContain(SAID);
  });
});

describe("only a waterfall takes e, = and Σ as totals", () => {
  const pick = async (kind: string) => {
    (document.querySelector(`#gallery .thumb[data-kind="${kind}"]`) as HTMLElement).click();
    await sleep(100);
  };
  it("on a waterfall they are not text cells", async () => {
    await boot();
    await pick("waterfall");
    paste(1, 1, "10\te\t20\r\n");
    expect(note()).not.toContain(SAID);
  });
  it("on a clustered chart they are", async () => {
    await boot();
    await pick("clustered");
    paste(1, 1, "10\te\t20\r\n");
    expect(note()).toContain("1 data cell holds no number");
  });
});
