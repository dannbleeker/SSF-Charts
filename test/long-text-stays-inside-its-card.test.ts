// @vitest-environment jsdom
import { readFileSync } from "fs";
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * Long text in a select or a swatch caption stays inside its card.
 *
 * A select is as wide as its longest option, so a saved template with a 60-character name made the template picker
 * 411 px wide in a 340 px card and the pane scrolled sideways; a series name with no break in it did the same to
 * its colour swatch caption (the Chart tab scrolled 155 px past the pane at 300). jsdom has no layout, so the rules are
 * checked as text and the markup they hang on is booted; the measured overflow at 300 and 350 px is the real-browser
 * script's.
 */
const css = readFileSync("src/taskpane/taskpane.css", "utf8");
/** The declaration block of the first rule whose selector is exactly `selector`. */
const rule = (selector: string): string => {
  const m = new RegExp(`(?:^|\\})\\s*${selector.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")}\\s*\\{([^}]*)\\}`, "m").exec(
    css,
  );
  return m?.[1] ?? "";
};

describe("long text", () => {
  it("cannot make a select wider than the container it is in", () => {
    const body = rule("select");
    expect(body, "a rule for select itself").toMatch(/max-width:\s*100%/);
    expect(body).toMatch(/min-width:\s*0/);
    expect(body, "cut with an ellipsis, not dropped").toMatch(/text-overflow:\s*ellipsis/);
  });

  it("can be broken in a series name's colour swatch caption", () => {
    const body = rule(".series-colors label");
    expect(body).toMatch(/overflow-wrap:\s*anywhere/);
    expect(body).toMatch(/max-width:\s*100%/);
  });

  it("is carried by the template picker as an option, with no width of its own", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    $("template-save").click();
    // The longest a template name can be: the name box's own limit.
    const name = "Omsætningsudviklingen regionalt fordelt pr forretningsområde 2025".slice(0, 60);
    $<HTMLInputElement>("template-name").value = name;
    $("template-name-ok").click();
    await sleep(50);
    const list = $<HTMLSelectElement>("template-list");
    expect([...list.options].map((o) => o.text)).toContain(name);
    expect(list.style.width, "no inline width that would beat the stylesheet").toBe("");
  });
});
