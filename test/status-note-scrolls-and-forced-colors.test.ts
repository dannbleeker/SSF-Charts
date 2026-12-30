import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";

/**
 * Two pane-wide CSS facts, read from the files (no layout engine here; headless Chromium at 320x450 and with forcedColors "active"
 * is the live check, 2026-12-24).
 * - A 900-character note in `.status-strip` left the working area 20 px at 320x450: the line is capped and scrolls, and the keyboard can reach it.
 * - In Windows high contrast the active tab, the chosen chart-type tile and the progress fill all lost what told them apart.
 */
const css = readFileSync("src/taskpane/taskpane.css", "utf8");
const html = readFileSync("src/taskpane/taskpane.html", "utf8");

function rule(selector: string, from = 0): string {
  const at = css.indexOf(`\n${selector} {`, from);
  expect(at, `no rule for ${selector}`).toBeGreaterThan(-1);
  return css.slice(at, css.indexOf("}", at));
}
const forced = css.slice(css.indexOf("@media (forced-colors: active)"));

/** The panel's own colours for a box hid that it was greyed out, as the note over the options said it was. */
it("a box or a list of the options looks greyed out where it is", () => {
  const greyed = rule(".options input:disabled,\n.options select:disabled");
  const own = rule('.options input[type="number"]');
  for (const what of ["color", "background"]) {
    const value = (from: string) => new RegExp(`\\n\\s*${what}: ([^;]+);`).exec(from)?.[1];
    expect(value(greyed)).toBeTruthy();
    expect(value(greyed)).not.toBe(value(own));
  }
});

describe("a very long note does not squeeze the working area", () => {
  it("the status line is capped and scrolls", () => {
    const line = rule(".status-line");
    expect(line).toMatch(/max-height:\s*\d+vh/);
    expect(line).toMatch(/overflow-y:\s*auto/);
  });

  it("Stop stays in sight while the line is scrolled", () => {
    expect(rule(".status-stop")).toMatch(/position:\s*sticky;\s*top:\s*0/);
  });

  it("the scrolling line is a keyboard stop with a name and a visible focus", () => {
    expect(html).toMatch(/<p class="status-line"[^>]*\btabindex="0"/);
    expect(html).toMatch(/<p class="status-line"[^>]*\baria-label="Status"/);
    expect(css).toMatch(/\n\.status-line:focus-visible \{/);
  });
});

describe("Windows high contrast", () => {
  it("has a forced-colors block, last in the file", () => {
    expect(css).toContain("@media (forced-colors: active)");
    expect(css.indexOf("@media (forced-colors: active)")).toBeGreaterThan(css.lastIndexOf(".status-stop[hidden]"));
  });

  it("the active tab and the chosen tile use the selection colours", () => {
    expect(forced).toMatch(/\.tabs \.tab\.active \{[^}]*background:\s*Highlight;[^}]*color:\s*HighlightText/);
    expect(forced).toMatch(/\.gallery button\.thumb\.active \{[^}]*background:\s*Highlight/);
    expect(forced).toMatch(/\.thumb-cap \{[^}]*color:\s*HighlightText/);
  });

  it("the mark in the header is drawn, not a gap", () => {
    expect(forced).toMatch(/\.mark i \{[^}]*forced-color-adjust:\s*none;[^}]*background:\s*CanvasText/);
  });

  it("the progress track and fill are not the same colour", () => {
    expect(forced).toMatch(/\.status-bar \{[^}]*background:\s*Canvas;[^}]*outline:\s*1px solid CanvasText/);
    expect(forced).toMatch(/\.status-bar > i \{[^}]*background:\s*Highlight/);
  });
});

describe("the status strip's Stop button", () => {
  it("is outside the part that wraps, so it stays on the first line", async () => {
    const { readFileSync } = await import("fs");
    const html = readFileSync("src/taskpane/taskpane.html", "utf8");
    expect(html).toMatch(
      /<span class="status-text"[\s\S]*id="status-elapsed"[\s\S]*<\/span><\/span\s*>[\s\S]*id="status-stop"/,
    );
    const css = readFileSync("src/taskpane/taskpane.css", "utf8");
    expect(/\n\.status-line \{[^}]*\}/.exec(css)![0]).not.toMatch(/flex-wrap/);
  });
});
