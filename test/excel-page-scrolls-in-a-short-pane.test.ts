import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";

/**
 * The Excel page shares taskpane.css, whose body is a fixed-height shell (`height: 100vh; overflow: hidden`) around a `.scroll`
 * middle that the Excel page does not have. In a pane shorter than about 600 px its note (the page's only voice) and the JSON box
 * were cut off with nothing to scroll (320x450 and 260x600, headless Chromium, 2026-12-24). The Excel body is `.page-flow`, which
 * lets the document scroll. No layout engine here, so this reads the two files; the screenshot is the live check.
 */
const css = readFileSync("src/taskpane/taskpane.css", "utf8");
const html = readFileSync("src/excel/excel.html", "utf8");
const taskpane = readFileSync("src/taskpane/taskpane.html", "utf8");

function rule(selector: string): string {
  const at = css.indexOf(`\n${selector} {`);
  expect(at, `no rule for ${selector}`).toBeGreaterThan(-1);
  return css.slice(at, css.indexOf("}", at));
}

describe("the Excel page scrolls in a short pane", () => {
  it("the Excel body is .page-flow and has no .scroll middle", () => {
    expect(html).toMatch(/<body class="page-flow">/);
    expect(html).not.toMatch(/class="scroll"/);
  });

  it("a .page-flow body is not a fixed-height, overflow-hidden shell", () => {
    const flow = rule("body.page-flow");
    expect(flow).toMatch(/height:\s*auto/);
    expect(flow).toMatch(/overflow:\s*auto/);
    expect(flow).not.toMatch(/overflow:\s*hidden/);
  });

  it("the PowerPoint pane keeps its shell: its own body is not .page-flow, and the base body still clips", () => {
    expect(taskpane).not.toMatch(/page-flow/);
    expect(taskpane).toMatch(/<div class="scroll">/);
    const body = rule("body");
    expect(body).toMatch(/height:\s*100vh/);
    expect(body).toMatch(/overflow:\s*hidden/);
  });
});
