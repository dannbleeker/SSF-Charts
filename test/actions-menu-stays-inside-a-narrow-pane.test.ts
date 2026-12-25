import { readFileSync } from "fs";
import { describe, expect, it } from "vitest";

/**
 * The ⋯ menu at 160 CSS px (a 320 px pane at 200% zoom), and on a pane too short for it. It is right-aligned on its button, and a
 * width it takes from its content ran out past the pane's left edge below about 199 px. jsdom has no layout, so the rules are
 * held as text: the button sits at the pane's right padding (`margin-left: auto`, as the primary button does not grow), the
 * ceiling is the pane's width less that padding, the floor may not exceed it (a min-width wins over a max-width), and the
 * height is held to what is above the action bar and scrolls.
 */
const css = readFileSync("src/taskpane/taskpane.css", "utf8");
const rule = (selector: string): string => {
  const esc = selector.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  return new RegExp(`(?:\\}|\\*/)\\s*${esc}\\s*\\{([^}]*)\\}`, "m").exec(css)?.[1] ?? "";
};

describe("the ⋯ menu in a narrow pane", () => {
  it("is never wider than what is left of the pane beside its button, and keeps its 180px floor where there is room", () => {
    const pad = /padding:\s*\d+px (\d+)px/.exec(rule(".action-bar"))?.[1];
    expect(pad, "the action bar's side padding").toBe("13");
    const body = rule(".actions-menu");
    expect(body).toMatch(/max-width:\s*calc\(100vw - 13px\)/);
    expect(body).toMatch(/min-width:\s*min\(180px,\s*calc\(100vw - 13px\)\)/);
    expect(rule(".more-wrap"), "the button is at the pane's right padding, so the ceiling holds").toMatch(
      /margin-left:\s*auto/,
    );
  });

  it("is held to the pane's height and scrolls, so its first items are never off the top", () => {
    const body = rule(".actions-menu");
    expect(body).toMatch(/max-height:\s*calc\(100vh - \d+px\)/);
    expect(body).toMatch(/overflow-y:\s*auto/);
    // The room left for the bar: its padding, its button and the menu's 6px gap.
    expect(Number(/max-height:\s*calc\(100vh - (\d+)px\)/.exec(body)?.[1])).toBeGreaterThanOrEqual(70);
  });
});
