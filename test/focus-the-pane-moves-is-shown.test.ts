// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { focusFirstUsable, focusInView } from "../src/taskpane/focus";

/** Focus went to the title box under the chart types, or to a question's button below its box's edge, and the view stayed: nobody saw it. */
afterEach(() => {
  document.body.innerHTML = "";
  Reflect.deleteProperty(Element.prototype, "scrollIntoView");
});

describe("a control the pane gives focus to", () => {
  it.each<[string, (el: HTMLElement) => void]>([
    ["directly", focusInView],
    ["as the first that can take it", (el) => focusFirstUsable([null, el])],
  ])("%s: comes into view by the shortest way", (_, give) => {
    const shown = vi.fn();
    Element.prototype.scrollIntoView = shown;
    document.body.innerHTML = '<input id="a">';
    const el = document.getElementById("a")!;
    give(el);
    expect(document.activeElement).toBe(el);
    expect(shown).toHaveBeenCalledWith({ block: "nearest", inline: "nearest" });
  });
});
