// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, exportCfg, sleep } from "./helpers/pane-boot";

/**
 * A browser fires no `change` for the entry that is already selected, so a starter the picker
 * went on showing could not be applied again after the chart had been changed.
 */
const picker = () => $<HTMLSelectElement>("template-list");
const pickStarter = () => {
  const sel = picker();
  sel.value = sel.querySelector<HTMLOptionElement>("option[value^='builtin:']")!.value;
  sel.dispatchEvent(new Event("change"));
};

describe("the template picker", () => {
  it("is back on its placeholder once a starter is applied, so the same starter applies again", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    pickStarter();
    await sleep(100);
    expect(picker().value, "the starter still shows as selected").toBe("");
    const applied = exportCfg().kind;
    (document.querySelector('#gallery .thumb[data-kind="pie"]') as HTMLElement).click();
    await sleep(60);
    expect(exportCfg().kind).toBe("pie");
    pickStarter();
    await sleep(100);
    expect(exportCfg().kind, "the same starter could not be applied a second time").toBe(applied);
  });

  it("keeps its place while the arrow keys go through the starters, until it is left", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    picker().dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowDown", bubbles: true }));
    pickStarter();
    await sleep(100);
    expect(picker().value).toMatch(/^builtin:/);
    picker().dispatchEvent(new Event("blur"));
    expect(picker().value).toBe("");
  });

  it("drops a saved template's name when a chart type is picked from the gallery", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const sel = picker();
    const opt = document.createElement("option");
    opt.value = "user:mine";
    sel.appendChild(opt);
    sel.value = "user:mine";
    (document.querySelector('#gallery .thumb[data-kind="pie"]') as HTMLElement).click();
    await sleep(60);
    expect(sel.value, "a stale template name is still showing").toBe("");
  });
});
