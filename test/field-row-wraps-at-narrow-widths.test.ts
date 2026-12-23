import { readFileSync } from "fs";
import { describe, expect, it } from "vitest";

/**
 * A `.field` (label + control) wraps instead of squeezing its control. Measured in Chromium at 175 CSS px (350 px pane
 * at 200% zoom): the Excel page's Chart type select was 79 px wide in a row whose label took 65 px, and five names
 * ("stacked", "clustered", "100%", "waterfall", "combo") did not fit. jsdom has no layout, so the rules are held as
 * text; the measured widths are the real-browser script's.
 */
const css = readFileSync("src/taskpane/taskpane.css", "utf8");
const rule = (selector: string): string => {
  const esc = selector.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  return new RegExp(`(?:\\}|\\*/)\\s*${esc}\\s*\\{([^}]*)\\}`, "m").exec(css)?.[1] ?? "";
};

describe("field rows at narrow widths", () => {
  it("lets the row wrap", () => {
    expect(rule(".field")).toMatch(/flex-wrap:\s*wrap/);
  });

  it("gives a text box and a select a readable width of their own, never wider than the row", () => {
    const body = css.match(/\.field input,\s*\.field select\s*\{([^}]*)\}/)?.[1] ?? "";
    expect(body).toMatch(/flex:\s*1 1 8rem/);
    expect(body).toMatch(/min-width:\s*min\(8rem,\s*100%\)/);
  });

  it("keeps the label and control on one line at normal widths (controls)", () => {
    expect(rule(".field")).toMatch(/display:\s*flex/);
    expect(rule(".field")).toMatch(/align-items:\s*center/);
    // The control still grows into the free space, as it did with `flex: 1`.
    expect(css.match(/\.field input,\s*\.field select\s*\{([^}]*)\}/)?.[1]).toMatch(/flex:\s*1\b/);
    // A checkbox keeps its own fixed size.
    expect(rule('input[type="checkbox"]')).toMatch(/flex:\s*0 0 auto/);
  });
});
