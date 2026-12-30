// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, exportCfg, sleep } from "./helpers/pane-boot";

/**
 * A decimal comma typed into a data cell is read like the same single cell pasted.
 *
 * Pasting "12,5" became 12.5 with a note; typing the same characters became a silent gap. A cell is asked when it is
 * LEFT (the `change` event), not on every key, because "1,234" passes through "1,2" on the way. The rule is the paste's:
 * what can only be a decimal comma (12,5 / 0,75 / 1.234,5) is rewritten and the pane says so; "1,234" keeps today's
 * reading (a US grouping, 1234); a formula's commas, a label and plain text are left alone.
 */
const cell = (r: number, c: number) =>
  document.querySelector<HTMLInputElement>(`#datasheet input[data-row="${r}"][data-col="${c}"]`)!;
/** Type `text` into a cell the way a person does: key by key, then leave the cell. */
const type = (r: number, c: number, text: string, leave = true) => {
  const el = cell(r, c);
  el.focus();
  for (let i = 1; i <= text.length; i++) {
    el.value = text.slice(0, i);
    el.dispatchEvent(new Event("input", { bubbles: true }));
  }
  if (leave) el.dispatchEvent(new Event("change", { bubbles: true }));
};
const paste = (r: number, c: number, text: string) => {
  const ev = new Event("paste", { bubbles: true, cancelable: true }) as Event & { clipboardData: unknown };
  ev.clipboardData = { getData: () => text };
  cell(r, c).dispatchEvent(ev);
};
const firstSeries = () => exportCfg().data.series[0].values as (number | null)[];
const note = () => $("host-note").textContent ?? "";
const boot = async () => {
  installHost([makeSlide("s1")]);
  await bootPane();
};

describe("a typed decimal comma", () => {
  it("is read as the number it says, and the cell shows it so, with the paste's own note", async () => {
    await boot();
    type(1, 1, "12,5");
    expect(cell(1, 1).value).toBe("12.5");
    expect(firstSeries()[0]).toBe(12.5);
    expect(note()).toContain("Read as European numbers");
    expect(note()).toContain("Rewrote 1 cell;");
  });

  it("gives the same cell, the same number and the same note as pasting the same text", async () => {
    await boot();
    paste(1, 1, "12,5\r\n");
    const pastedCell = cell(1, 1).value;
    const pastedNote = note();
    type(1, 2, "12,5");
    expect(cell(1, 2).value).toBe(pastedCell);
    expect(note()).toBe(pastedNote);
    expect(firstSeries().slice(0, 2)).toEqual([12.5, 12.5]);
  });

  it.each([
    ["0,75", "0.75", 0.75],
    ["1.234,5", "1234.5", 1234.5],
    ["-12,5", "-12.5", -12.5],
    ["12,5%", "12.5%", 12.5],
  ])("rewrites %s to %s", async (typed, shown, value) => {
    await boot();
    type(1, 1, typed);
    expect(cell(1, 1).value).toBe(shown);
    expect(firstSeries()[0]).toBe(value);
  });

  it("is read by the sheet at every key, and the box changes when the cell is left", async () => {
    await boot();
    type(1, 1, "12,5", false);
    expect(firstSeries()[0], "the chart already reads what was typed").toBe(12.5);
    expect(cell(1, 1).value, "the box is not rewritten under the person's fingers").toBe("12,5");
    expect(note()).not.toContain("European");
    cell(1, 1).dispatchEvent(new Event("change", { bubbles: true }));
    expect(cell(1, 1).value).toBe("12.5");
    expect(note()).toContain("Rewrote 1 cell;");
  });

  it("does not turn the 1,2 on the way to 1,234 into 1.2 for good", async () => {
    await boot();
    type(1, 1, "1,234", false);
    expect(firstSeries()[0], "1,234 keeps today's reading: a US grouping").toBe(1234);
    cell(1, 1).dispatchEvent(new Event("change", { bubbles: true }));
    expect(cell(1, 1).value).toBe("1,234");
    expect(firstSeries()[0]).toBe(1234);
    expect(note()).not.toContain("European");
  });

  it("is left alone where it cannot only be a decimal comma", async () => {
    await boot();
    for (const text of ["12,345", "1,234,567", "1.234", "12.5", "abc,def", "12,5 kg", "1,5,5", "12,"]) {
      type(1, 1, text);
      expect(cell(1, 1).value, text).toBe(text);
    }
  });

  it("never touches a formula, whichever separates its arguments", async () => {
    await boot();
    for (const text of ["=SUM(1,5)", "=SUM(1;5)", "=MAX(2,3)", "=1,5", "= 1,5", "=SUM(0,5;1,5)"]) {
      type(1, 1, text);
      expect(cell(1, 1).value, text).toBe(text);
    }
    type(1, 1, "=SUM(2,3)");
    expect(firstSeries()[0], "the formula still sums its two arguments").toBe(5);
  });

  it("never touches a label: row 0 and column 0 are words", async () => {
    await boot();
    type(0, 2, "1,5");
    type(2, 0, "0,75");
    expect(cell(0, 2).value).toBe("1,5");
    expect(cell(2, 0).value).toBe("0,75");
    expect(note()).not.toContain("European");
  });

  it("makes an English user's typed 1,2 visible with the note, as it does for anyone", async () => {
    await boot();
    type(1, 1, "1,2");
    expect(cell(1, 1).value).toBe("1.2");
    expect(note()).toContain("Rewrote 1 cell; edit it if it is wrong.");
  });

  it("is one undo step with the typing, and redoes to the number as read", async () => {
    await boot();
    const before = cell(1, 1).value;
    type(1, 1, "12,5");
    const ctrl = (key: string) =>
      cell(1, 1).dispatchEvent(new KeyboardEvent("keydown", { key, ctrlKey: true, bubbles: true, cancelable: true }));
    ctrl("z");
    await sleep(10);
    expect(cell(1, 1).value, "one Ctrl+Z puts back what was there before the typing").toBe(before);
    ctrl("y");
    await sleep(10);
    expect(cell(1, 1).value).toBe("12.5");
  });
});

describe("a box the grid rebuilt while it was being typed in", () => {
  it("writes nothing back over a paste (Chromium says change for a box as it removes it)", async () => {
    await boot();
    const old = cell(1, 1);
    type(1, 1, "1,5", false);
    paste(1, 1, "100\t200\r\n300\t400\r\n");
    old.dispatchEvent(new Event("change", { bubbles: true }));
    expect(cell(1, 1).value).toBe("100");
    expect(firstSeries()[0]).toBe(100);
  });
});
