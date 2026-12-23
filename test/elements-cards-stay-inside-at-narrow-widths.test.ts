import { readFileSync } from "fs";
import { describe, expect, it } from "vitest";

/**
 * The Elements cards at 175 CSS px (a 350 px pane at 200% zoom). Measured in Chromium before the change: the Harvey
 * ball's "Fill" label stuck out of its card by 18 px and its slider by 16 px, and the Checkbox and Table cards'
 * Insert buttons by 2.4 and 2.8 px. jsdom has no layout, so the rules are held as text; the measured positions at 175
 * to 500 CSS px are the real-browser script's.
 */
const css = readFileSync("src/taskpane/taskpane.css", "utf8");
const rule = (selector: string): string => {
  const esc = selector.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  return new RegExp(`(?:\\}|\\*/)\\s*${esc}\\s*\\{([^}]*)\\}`, "m").exec(css)?.[1] ?? "";
};

describe("Elements cards at narrow widths", () => {
  it("lets the name row wrap, so a long name and its Insert button do not push past the card", () => {
    expect(rule(".el-top")).toMatch(/flex-wrap:\s*wrap/);
    expect(rule(".el-name")).toMatch(/min-width:\s*0/);
  });

  it("lets a control line shrink below its content and never outgrow the card", () => {
    const body = rule(".el-ctl");
    expect(body).toMatch(/min-width:\s*0/);
    expect(body).toMatch(/max-width:\s*100%/);
  });

  it("keeps what already held (controls)", () => {
    expect(rule(".el-ctl")).toMatch(/flex-wrap:\s*wrap/);
    expect(rule('.el-ctl input[type="range"]')).toMatch(/flex:\s*1 1 5rem/);
    expect(rule(".el-top")).toMatch(/display:\s*flex/);
    expect(rule(".el-name")).toMatch(/margin-right:\s*auto/);
  });
});
