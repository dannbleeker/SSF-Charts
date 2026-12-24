import { readFileSync } from "fs";
import { describe, expect, it } from "vitest";

/**
 * The pane at 300 px, and at 175 CSS px (a 350 px pane at 200% zoom): nothing is cut and nothing scrolls sideways.
 *
 * Measured in Chromium before the change: at 300 px the "Automation" tab was cut with an ellipsis (74 px of word in a
 * 70 px tab); at 175 CSS px three of four tabs were, the ⋯ button sat at 193 px in a 175 px pane, and the pane scrolled
 * 18 to 46 px sideways (the action bar, the chart-option toggles, the Size row, the Harvey-ball slider, the process
 * flow card). jsdom has no layout, so the rules that fix each are held here as text; the measured positions at 300,
 * 350 and 175 CSS px, light and dark, are the real-browser script's.
 */
const css = readFileSync("src/taskpane/taskpane.css", "utf8");
const rule = (selector: string): string => {
  const esc = selector.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  return new RegExp(`(?:\\}|\\*/)\\s*${esc}\\s*\\{([^}]*)\\}`, "m").exec(css)?.[1] ?? "";
};

describe("narrow pane", () => {
  it("lets the tab row wrap and keeps each tab's whole word", () => {
    expect(rule(".tabs")).toMatch(/flex-wrap:\s*wrap/);
    const tab = rule(".tabs .tab");
    expect(tab, "the word is the tab's smallest size").toMatch(/min-width:\s*max-content/);
    expect(tab, "never wider than the bar").toMatch(/max-width:\s*100%/);
    expect(tab, "tabs still share a row equally when they fit").toMatch(/flex:\s*1 1 0/);
  });

  it("lets the primary action button shrink, so the ⋯ button stays inside the pane", () => {
    const body = rule(".action-bar .primary");
    expect(body).toMatch(/min-width:\s*0/);
    expect(body, "it may shrink").toMatch(/flex:\s*0 1 auto/);
  });

  it("holds the chart-option toggles to the card: minmax(0, 1fr) columns, one column under 260 px", () => {
    expect(rule(".togs")).toMatch(/grid-template-columns:\s*minmax\(0,\s*1fr\)\s+minmax\(0,\s*1fr\)/);
    expect(css).toMatch(
      /@media \(max-width:\s*260px\)\s*\{\s*\.togs\s*\{[^}]*grid-template-columns:\s*minmax\(0,\s*1fr\)\s*;/,
    );
  });

  it("lets the Size row, the Harvey-ball slider and the process-flow row wrap inside their cards", () => {
    expect(rule(".element-row label")).toMatch(/flex-wrap:\s*wrap/);
    expect(rule(".el-ctl")).toMatch(/flex-wrap:\s*wrap/);
    expect(rule('.el-ctl input[type="range"]')).toMatch(/min-width:\s*0/);
    expect(rule(".el-ctl-row label")).toMatch(/flex-wrap:\s*wrap/);
    expect(rule(".el-body.el-col"), "a wrapping column sizes its line from its widest item").toMatch(
      /flex-wrap:\s*nowrap/,
    );
  });

  it("wraps the header, so the Excel page's title and tagline take turns instead of three lines", () => {
    expect(rule(".pane-header")).toMatch(/flex-wrap:\s*wrap/);
  });

  it("puts the chart gallery in two columns under 260 px, where three cut every caption", () => {
    expect(rule(".gallery")).toMatch(/repeat\(3,\s*minmax\(0,\s*1fr\)\)/);
    expect(css).toMatch(
      /@media \(max-width:\s*260px\)\s*\{\s*\.gallery\s*\{[^}]*grid-template-columns:\s*repeat\(2,\s*minmax\(0,\s*1fr\)\)\s*;/,
    );
  });
});
