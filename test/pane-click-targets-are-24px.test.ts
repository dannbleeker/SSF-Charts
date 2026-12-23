import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";

/**
 * THE SMALL CLICK TARGETS ARE 24 x 24 CSS PX AT LEAST (nit 1; WCAG 2.5.8).
 *
 * Measured in Chrome on the built pane at 300, 350 and 500 px and at 200% zoom (every button, box, select, summary and the
 * label of every tick box): the "Paste straight from Excel" disclosure was 17 px tall, the series colour pickers 22 x 18, the
 * Size boxes 52 x 21 and the tick-box labels 20 px tall. jsdom has no layout, so this reads the rules that set those sizes; the
 * browser audit that found them and shows none left is in the commit message.
 */
const css = readFileSync("src/taskpane/taskpane.css", "utf8");

/** The declarations of the first rule whose selector list is exactly `selector`. */
function rule(selector: string): Record<string, string> {
  const esc = selector.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const m = new RegExp(`(?:^|\\})\\s*${esc}\\s*\\{([^}]*)\\}`, "m").exec(css);
  expect(m, `a rule for ${selector}`).not.toBeNull();
  const out: Record<string, string> = {};
  for (const d of m![1].replace(/\/\*[\s\S]*?\*\//g, "").split(";")) {
    const i = d.indexOf(":");
    if (i > 0) out[d.slice(0, i).trim()] = d.slice(i + 1).trim();
  }
  return out;
}
const px = (v: string | undefined) => (v && /^[\d.]+px$/.test(v) ? parseFloat(v) : 0);

describe("the pane's small click targets", () => {
  it("series colour pickers are at least 24 x 24", () => {
    const r = rule('.series-colors input[type="color"]');
    expect(px(r.width)).toBeGreaterThanOrEqual(24);
    expect(px(r.height)).toBeGreaterThanOrEqual(24);
  });
  it('the "Paste straight from Excel" disclosure is at least 24 high', () => {
    expect(px(rule(".rows-help > summary")["min-height"])).toBeGreaterThanOrEqual(24);
  });
  it("the Size boxes are at least 24 high", () => {
    const r = rule("#chart-w,\n#chart-h");
    expect(px(r.height)).toBeGreaterThanOrEqual(24);
    expect(r["box-sizing"]).toBe("border-box");
  });
  it("the label of a tick box in the toggles and the size row is at least 24 high", () => {
    expect(px(rule(".togs label")["min-height"])).toBeGreaterThanOrEqual(24);
    expect(px(rule(".element-row label")["min-height"])).toBeGreaterThanOrEqual(24);
  });
  it("CONTROL: the parser reads a rule it was not written for (a 15 px mark stays 15)", () => {
    expect(px(rule(".rows-help > summary::before").width)).toBe(15);
  });
});
