import { readFileSync } from "fs";
import { describe, expect, it } from "vitest";

/**
 * The ⋯ menu at 160 CSS px (a 320 px pane at 200% zoom). It is right-aligned on its button, and a width it takes from its
 * content ran out past the pane's left edge below about 199 px. jsdom has no layout, so the rules are held as text: the
 * ceiling is the pane's width less the action bar's right padding, and the floor may not exceed it (a min-width wins over a max-width).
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
  });
});
