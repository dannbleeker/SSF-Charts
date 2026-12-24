// @vitest-environment jsdom
import { readFileSync } from "fs";
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane } from "./helpers/pane-boot";
import { t } from "../src/taskpane/i18n";

/**
 * Every cell of the datasheet is a Tab stop, as in PowerPoint's own tables, so a 20 x 10 sheet cost 200 presses to reach the controls
 * below it. A button before the grid, in sight only while the keyboard has it, moves focus to the first control after the grid.
 */
describe("the datasheet's skip button", () => {
  it("is the first thing before the grid, says what it does, and goes through the catalogue", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const skip = $<HTMLButtonElement>("skip-datasheet");
    expect(skip.textContent?.trim()).toBe("Skip the datasheet");
    expect(t("Skip the datasheet")).toBe("Skip the datasheet");
    expect(skip.nextElementSibling).toBe($("datasheet"));
  });

  it("moves focus to the first control after the grid", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const first = $("datasheet").querySelector<HTMLElement>(".sheet-controls button")!;
    expect(first, "set-up: the sheet has controls after its grid").toBeTruthy();
    $("skip-datasheet").click();
    expect(document.activeElement).toBe(first);
  });

  it("is hidden until it has keyboard focus", () => {
    const css = readFileSync("src/taskpane/taskpane.css", "utf8");
    expect(css).toMatch(/\.skip-link\s*\{[^}]*position:\s*absolute[^}]*clip-path:\s*inset\(50%\)/);
    expect(css).toMatch(/\.skip-link:focus-visible\s*\{[^}]*position:\s*static[^}]*clip-path:\s*none/);
  });
});
