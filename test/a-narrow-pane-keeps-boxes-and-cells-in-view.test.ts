import { readFileSync } from "fs";
import { describe, expect, it } from "vitest";

/**
 * A narrow pane, or a pane at 200% zoom. jsdom has no layout, so the rules are held here as text; the positions were
 * measured in Chromium at 180, 210 and 280 CSS px.
 */
const css = readFileSync("src/taskpane/taskpane.css", "utf8");
const panel = readFileSync("src/taskpane/options-panel.ts", "utf8");

describe("a narrow pane", () => {
  it("scrolls a narrow datasheet of few columns, and a focused cell clear of its label column", () => {
    expect(css).toMatch(
      /\.sheet-scroll:not\(\.wide\)\s*\{[^}]*overflow-x:\s*auto;[^}]*scroll-padding-left:\s*var\(--sheet-first\)/,
    );
    expect(css).toMatch(/\n {2}\.sheet-scroll:not\(\.wide\)\s*\{\s*scroll-padding-left:\s*0/);
  });

  it("runs a row that starts with a tick box as text, so the box stays beside its first word", () => {
    expect(css).toMatch(/\.fgroup-body > \.tickrow\s*\{[^}]*display:\s*block/);
    // the CAGR arrow, the difference arrow and the value line
    expect(panel.match(/className = "wide tickrow"/g)).toHaveLength(3);
  });

  it("lets the full-width rule of an option group leave a tick row and the series colours their own display", () => {
    const wide = [...css.matchAll(/^\.fgroup-body > div\.wide[^{]*/gm)].map((m) => m[0].trim());
    expect(wide).toHaveLength(1);
    expect(wide[0]).toContain(":not(.tickrow, .series-colors)");
  });

  it("wraps a group's badge under its name and keeps the chevron beside them", () => {
    expect(css).toMatch(/\.fgroup-head\s*\{[^}]*flex-wrap:\s*wrap/);
    expect(/\.fgroup > summary\s*\{([^}]*)\}/.exec(css)?.[1]).not.toMatch(/flex-wrap/);
    expect(panel).toContain('<span class="fgroup-head">');
  });

  it("keeps an element card's tick box beside its words", () => {
    expect(css.match(/\.element-row label\.check\s*\{\s*flex-wrap:\s*nowrap/g)).toHaveLength(1);
  });
});
