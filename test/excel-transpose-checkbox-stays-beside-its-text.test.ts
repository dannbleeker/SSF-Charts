import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";

/**
 * The Excel page's "Series run across the top row (transpose)" checkbox stood on a line of its own, centred above its text, in a
 * pane about 350 px wide (driven in Excel for the web, 2026-12-23). `.field input` asks every control for 8rem and no less, and
 * `.field` wraps, so the box took 8rem and pushed its text to the next line. A field that holds a checkbox is `.field-check`: it does
 * not wrap and its box is its own size. No layout engine here, so this reads the two files; the screenshot is the live check.
 */
const css = readFileSync("src/taskpane/taskpane.css", "utf8");
const html = readFileSync("src/excel/excel.html", "utf8");

/** The declarations of the first rule whose selector is exactly `selector`. */
function rule(selector: string): string {
  const at = css.indexOf(`\n${selector} {`);
  expect(at, `no rule for ${selector}`).toBeGreaterThan(-1);
  return css.slice(at, css.indexOf("}", at));
}

describe("a checkbox field keeps its box beside its text", () => {
  it("the transpose field is a .field-check", () => {
    expect(html).toMatch(/<label class="field field-check">\s*<input type="checkbox" id="transpose"/);
  });

  it("a .field-check does not wrap, and its checkbox is not asked for 8rem", () => {
    expect(rule(".field.field-check")).toMatch(/flex-wrap:\s*nowrap/);
    const box = rule('.field.field-check input[type="checkbox"]');
    expect(box).toMatch(/min-width:\s*0\b/);
    expect(box).toMatch(/flex:\s*0 0 auto/);
  });

  it("no other field holds a checkbox, so the pane's own checkboxes are not in a .field", () => {
    const index = readFileSync("index.html", "utf8");
    expect(index).not.toMatch(/<label class="field[^"]*"[^>]*>[^<]*<input[^>]*type="checkbox"/);
  });
});
