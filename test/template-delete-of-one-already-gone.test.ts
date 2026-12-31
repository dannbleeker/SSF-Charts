// @vitest-environment jsdom
import { afterAll, describe, expect, it } from "vitest";
import { $, bootPane, sleep } from "./helpers/pane-boot";
import { installHost, makeSlide } from "./helpers/office-host";

// Another pane can remove a template while this one still lists it. Delete then offered an Undo that said "Restored template"
// and stored nothing.
afterAll(async () => {
  await sleep(250);
});
const TKEY = "ssf-charts-templates";

describe("Delete template for a template another pane already removed", () => {
  it("says it was already gone and offers no Undo", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    $("template-save").click();
    $<HTMLInputElement>("template-name").value = "Revenue";
    $("template-name-ok").click();
    await sleep(20);
    const picker = $<HTMLSelectElement>("template-list");
    picker.value = "user:Revenue";
    picker.dispatchEvent(new Event("change", { bubbles: true }));
    window.localStorage.setItem(TKEY, "{}");
    $("template-delete").click();
    expect($("host-note").textContent).toBe("“Revenue” was already deleted, so there is nothing to delete.");
    expect($("template-undo-row").hidden).toBe(true);
  });

  it("says so when it is picked, and takes it off the list", async () => {
    $("template-save").click();
    $<HTMLInputElement>("template-name").value = "Costs";
    $("template-name-ok").click();
    await sleep(20);
    window.localStorage.setItem(TKEY, "{}");
    const picker = $<HTMLSelectElement>("template-list");
    picker.value = "user:Costs";
    picker.dispatchEvent(new Event("change", { bubbles: true }));
    expect($("host-note").textContent).toBe("“Costs” was already deleted.");
    expect([...picker.options].map((o) => o.value)).not.toContain("user:Costs");
  });
});
