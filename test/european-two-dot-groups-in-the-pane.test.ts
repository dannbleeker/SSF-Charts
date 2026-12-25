// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { bootPane, exportCfg } from "./helpers/pane-boot";

const cell = (r: number, c: number) =>
  document.querySelector<HTMLInputElement>(`#datasheet input[data-row="${r}"][data-col="${c}"]`)!;
const paste = (r: number, c: number, text: string) => {
  const ev = new Event("paste", { bubbles: true, cancelable: true }) as Event & { clipboardData: unknown };
  ev.clipboardData = { getData: () => text };
  cell(r, c).dispatchEvent(ev);
};
const values = () => exportCfg().data.series[0].values as (number | null)[];

describe("a whole-number table with dot groups", () => {
  it("is read as whole numbers: 987.654 is not 987.654", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    paste(1, 1, "1.234.567\t987.654\t2.500\r\n");
    expect(values().slice(0, 3)).toEqual([1234567, 987654, 2500]);
  });
  it("a lone typed 1.234.567 is a number, not a gap", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const el = cell(1, 1);
    el.value = "1.234.567";
    el.dispatchEvent(new Event("input", { bubbles: true }));
    el.dispatchEvent(new Event("change", { bubbles: true }));
    expect(values()[0]).toBe(1234567);
  });
});
