// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane } from "./helpers/pane-boot";

const cell = (r: number, c: number) =>
  document.querySelector<HTMLInputElement>(`#datasheet input[data-row="${r}"][data-col="${c}"]`)!;
const paste = (r: number, c: number, text: string) => {
  const ev = new Event("paste", { bubbles: true, cancelable: true }) as Event & { clipboardData: unknown };
  ev.clipboardData = { getData: () => text };
  cell(r, c).dispatchEvent(ev);
};
const note = () => $("host-note").textContent ?? "";
const boot = async () => {
  installHost([makeSlide("s1")]);
  await bootPane();
};

/** Value cells of a paste that hold text become gaps; the Excel page says how many, and now the pane's paste does too (one rule). */
describe("a paste says how many value cells held no number", () => {
  it("counts the text cells of the block", async () => {
    await boot();
    paste(1, 1, "10\tn/a\ttbd\r\n20\t30\t40\r\n");
    expect(note()).toContain("2 data cells hold no number");
  });
  it("says one cell in the singular", async () => {
    await boot();
    paste(1, 1, "10\tn/a\t30\r\n");
    expect(note()).toContain("1 data cell holds no number");
  });
  it("says nothing when every value is a number or blank, or the text is a label", async () => {
    await boot();
    paste(1, 1, "10\t\t30\r\n");
    expect(note()).not.toContain("hold no number");
    paste(0, 1, "Q1\tQ2\tQ3\r\nName\t1\t2\r\n");
    expect(note()).not.toContain("hold no number");
  });
  it("is added to the paste's other note, not instead of it", async () => {
    await boot();
    paste(1, 1, "12,5\tn/a\t3,5\r\n");
    expect(note()).toContain("Read as European numbers");
    expect(note()).toContain("1 data cell holds no number");
  });
});
