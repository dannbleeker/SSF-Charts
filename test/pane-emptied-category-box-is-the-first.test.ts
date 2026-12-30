// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { bootPane } from "./helpers/pane-boot";

// An emptied from/to box stored category -1 with the chart, and the box came back as 0 when it was opened again.
describe("an emptied category box of a pair", () => {
  it.each(["Difference arrow from category", "CAGR arrow from category"])(
    "%s: stores the first category and shows it when left",
    async (name) => {
      installHost([makeSlide("s1")]);
      await bootPane();
      const { state } = await import("../src/taskpane/pane-state");
      const box = document.querySelector<HTMLInputElement>(`[aria-label="${name}"]`)!;
      const tick = box.closest("div.wide")!.querySelector<HTMLInputElement>('input[type="checkbox"]')!;
      tick.checked = true;
      tick.dispatchEvent(new Event("change"));
      box.value = "";
      box.dispatchEvent(new Event("input"));
      const pair = name.startsWith("Diff") ? state.decorations.difference : state.decorations.cagr;
      expect((pair as { from: number }).from).toBe(0);
      expect(box.value, "rewritten while typing").toBe("");
      box.dispatchEvent(new Event("change"));
      expect(box.value).toBe("1");
    },
  );
});
