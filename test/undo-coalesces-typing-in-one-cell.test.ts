// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { bootPane, exportCfg, importConfig } from "./helpers/pane-boot";

// Every keystroke was its own undo step: typing a 30-character label and pressing Ctrl+Z removed one character, and
// ~100 keystrokes pushed the structure edits out of the 100-step history. Typing in ONE cell is one step.
const base = {
  kind: "stacked",
  width: 400,
  height: 300,
  data: {
    categories: ["x", "y"],
    series: [
      { name: "A", values: [1, 2] },
      { name: "B", values: [3, 4] },
    ],
  },
};
const cell = (r: number, c: number) =>
  document.querySelector<HTMLInputElement>(`#datasheet input[data-row="${r}"][data-col="${c}"]`)!;
const keystrokes = (el: HTMLInputElement, text: string) => {
  for (let i = 1; i <= text.length; i++) {
    el.value = text.slice(0, i);
    el.dispatchEvent(new Event("input", { bubbles: true }));
  }
};
const leave = (el: HTMLInputElement) => el.dispatchEvent(new FocusEvent("focusout", { bubbles: true }));
const key = (k: string, init: KeyboardEventInit = {}) =>
  document.dispatchEvent(
    new KeyboardEvent("keydown", { key: k, ctrlKey: true, bubbles: true, cancelable: true, ...init }),
  );
const seriesName = (i: number): string => exportCfg().data.series[i].name;

async function boot() {
  installHost([makeSlide("s1")]);
  await bootPane();
  await importConfig(base);
}

describe("undo steps follow what the person did, not each keystroke", () => {
  it("Ctrl+Z after typing a label into a cell restores the previous value in one step; redo restores the label", async () => {
    await boot();
    keystrokes(cell(1, 0), "Revenue");
    expect(seriesName(0)).toBe("Revenue");
    key("z");
    expect(seriesName(0)).toBe("A");
    key("y");
    expect(seriesName(0)).toBe("Revenue");
    key("z");
    expect(seriesName(0)).toBe("A");
  });

  it("a long label does not use up the history: a structure edit before it stays reachable", async () => {
    await boot();
    const add = [...document.querySelectorAll<HTMLButtonElement>("#datasheet .sheet-controls button")].find((b) =>
      b.textContent!.includes("+ Row"),
    )!;
    const rows = () => document.querySelectorAll("#datasheet tr").length;
    const before = rows();
    add.click();
    expect(rows()).toBe(before + 1);
    keystrokes(cell(1, 0), "x".repeat(150));
    leave(cell(1, 0));
    keystrokes(cell(1, 0), "y".repeat(150));
    key("z");
    expect(seriesName(0)).toBe("x".repeat(150));
    key("z");
    expect(seriesName(0)).toBe("A");
    key("z");
    expect(rows()).toBe(before);
  });

  it("moving to another cell ends the step", async () => {
    await boot();
    keystrokes(cell(1, 0), "Rev");
    keystrokes(cell(2, 0), "Cost");
    expect(seriesName(1)).toBe("Cost");
    key("z");
    expect(seriesName(1)).toBe("B");
    expect(seriesName(0)).toBe("Rev");
    key("z");
    expect(seriesName(0)).toBe("A");
  });

  it("leaving a cell and coming back to type again is a new step", async () => {
    await boot();
    keystrokes(cell(1, 0), "Rev");
    leave(cell(1, 0));
    keystrokes(cell(1, 0), "Revenue");
    key("z");
    expect(seriesName(0)).toBe("Rev");
    key("z");
    expect(seriesName(0)).toBe("A");
  });

  it("typing back to the starting value leaves no step behind", async () => {
    await boot();
    keystrokes(cell(1, 0), "AB");
    cell(1, 0).value = "A";
    cell(1, 0).dispatchEvent(new Event("input", { bubbles: true }));
    // Nothing of the typing is left to undo, so Ctrl+Z reaches the step before it: the chart import.
    key("z");
    expect(seriesName(0)).not.toBe("A");
  });
});
