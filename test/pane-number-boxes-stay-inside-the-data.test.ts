// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { bootPane, importConfig } from "./helpers/pane-boot";

/**
 * The category boxes of the arrows stored what was typed above their maximum (999999), the Difference arrow's series box had no maximum
 * and kept 1.5 as 0.5, and the pie's explode box said "e.g. 1" and took only commas.
 */
const cfg = (kind: string, extra: object = {}) => ({
  kind,
  title: "T",
  width: 400,
  height: 260,
  data: {
    categories: ["a", "b", "c", "d"],
    series: [
      { name: "S1", values: [1, 2, 3, 4] },
      { name: "S2", values: [2, 3, 4, 5] },
    ],
  },
  ...extra,
});
const box = (name: string) => document.querySelector<HTMLInputElement>(`[aria-label="${name}"]`)!;
const type = (el: HTMLInputElement, v: string) => {
  el.value = v;
  el.dispatchEvent(new Event("input", { bubbles: true }));
};

describe("the Difference arrow's boxes", () => {
  async function boot() {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importConfig(cfg("stacked"));
    const { state } = await import("../src/taskpane/pane-state");
    const tick = box("Difference arrow");
    tick.checked = true;
    tick.dispatchEvent(new Event("change"));
    return state;
  }

  it("clamps a category above the number of categories", async () => {
    const state = await boot();
    type(box("Difference arrow to category"), "999999");
    expect(state.decorations.difference?.to).toBe(3);
    type(box("Difference arrow from category"), "999999");
    expect(state.decorations.difference?.from).toBe(3);
    box("Difference arrow to category").dispatchEvent(new Event("change"));
    expect(box("Difference arrow to category").value).toBe("4");
  });

  it("keeps the series a whole number, no higher than the series there are, and puts it back when left", async () => {
    const state = await boot();
    const s = box("Difference arrow series");
    type(s, "1.5");
    expect(state.decorations.difference?.series, "1.5 stored 0.5").toBe(0);
    type(s, "99");
    expect(state.decorations.difference?.series).toBe(1);
    s.dispatchEvent(new Event("change"));
    expect(s.value).toBe("2");
    type(s, "0");
    expect(state.decorations.difference?.series).toBeUndefined();
  });

  it("follows the sheet: a series added with + Row can be named at once", async () => {
    const state = await boot();
    const add = [...document.querySelectorAll<HTMLButtonElement>("#datasheet .sheet-controls button")].find(
      (b) => b.textContent === "+ Row",
    )!;
    add.click();
    expect(box("Difference arrow series").max).toBe("3");
    type(box("Difference arrow series"), "3");
    expect(state.decorations.difference?.series, "3 was clamped to the old 2").toBe(2);
  });
});

describe("the pie's explode box", () => {
  it("says it is a list, and takes commas, semicolons and spaces between the slides", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importConfig(cfg("pie"));
    const input = [...document.querySelectorAll<HTMLInputElement>("input[type=text]")].find((i) =>
      i.placeholder.startsWith("e.g. 1"),
    )!;
    expect(input.placeholder).toBe("e.g. 1, 3");
    expect(input.style.width, "a fixed 48px clipped the placeholder").toMatch(/10ch/);
    const { currentConfig } = await import("../src/taskpane/pane-state");
    for (const [typed, expected] of [
      ["1, 3", [0, 2]],
      ["1;3", [0, 2]],
      ["1 3", [0, 2]],
      ["2 ; 4", [1, 3]],
    ] as const) {
      type(input, typed);
      expect(currentConfig().pie?.explode, typed).toEqual(expected);
    }
  });
});
