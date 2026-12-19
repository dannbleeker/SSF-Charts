// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * Ctrl+Z / Ctrl+Y answer for the datasheet, which lives on the Chart tab. Over a button or select
 * on another tab they reverted data the user could not see.
 */
const cell = (r: number, c: number) =>
  document.querySelector<HTMLInputElement>(`#datasheet input[data-row="${r}"][data-col="${c}"]`)!;
const key = (target: HTMLElement, k: string, shift = false) => {
  const e = new KeyboardEvent("keydown", { key: k, ctrlKey: true, shiftKey: shift, bubbles: true, cancelable: true });
  target.dispatchEvent(e);
  return e;
};
async function typeThenLeaveTo(tab: string) {
  installHost([makeSlide("s1")]);
  await bootPane();
  const el = cell(1, 1);
  el.focus();
  el.value = "777";
  el.dispatchEvent(new Event("input", { bubbles: true }));
  await sleep(50);
  (document.querySelector(`.tab[data-tab="${tab}"]`) as HTMLElement).click();
}

describe("Ctrl+Z / Ctrl+Y on a tab other than Chart", () => {
  for (const [tab, id] of [
    ["elements", "harvey-pct"],
    ["agenda", "agenda-insert"],
    ["automation", "json-export"],
  ] as const) {
    it(`leave the datasheet and the key alone (${tab})`, async () => {
      await typeThenLeaveTo(tab);
      const e = key($(id), "z");
      await sleep(50);
      expect(cell(1, 1).value, `Ctrl+Z on the ${tab} tab reverted the hidden datasheet`).toBe("777");
      expect(e.defaultPrevented).toBe(false);
    });
  }

  it("still undo and redo the datasheet on the Chart tab", async () => {
    await typeThenLeaveTo("elements");
    (document.querySelector('.tab[data-tab="chart"]') as HTMLElement).click();
    const target = $("insert");
    key(target, "z");
    await sleep(50);
    expect(cell(1, 1).value).not.toBe("777");
    key(target, "y");
    await sleep(50);
    expect(cell(1, 1).value).toBe("777");
  });
});
