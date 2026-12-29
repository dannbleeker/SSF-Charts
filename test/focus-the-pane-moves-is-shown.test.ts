// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { focusFirstUsable, focusInView, giveFocusBack } from "../src/taskpane/focus";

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

  it("back, after a run: leaves the view where the person has scrolled it", () => {
    const shown = vi.fn();
    Element.prototype.scrollIntoView = shown;
    document.body.innerHTML = '<button id="a" disabled></button><button id="b"></button>';
    giveFocusBack([document.getElementById("a"), document.getElementById("b")]);
    expect(document.activeElement!.id).toBe("b");
    expect(shown).not.toHaveBeenCalled();
  });
});
