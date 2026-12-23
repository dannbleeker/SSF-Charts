// @vitest-environment jsdom
import { afterAll, describe, expect, it } from "vitest";
import { $, bootPane, sleep } from "./helpers/pane-boot";
import { installHost, makeSlide } from "./helpers/office-host";

/**
 * Delete with no template of the person's own selected did nothing and said nothing, and a real delete said
 * nothing about which template went.
 */
afterAll(async () => {
  await sleep(250);
});
const TKEY = "ssf-charts-templates";
const note = () => $("host-note").textContent ?? "";
const saved = () => Object.keys(JSON.parse(window.localStorage.getItem(TKEY) ?? "{}"));
const save = async (name: string) => {
  $("template-save").click();
  $<HTMLInputElement>("template-name").value = name;
  $("template-name-ok").click();
  await sleep(20);
};
const pick = (value: string) => {
  const picker = $<HTMLSelectElement>("template-list");
  picker.value = value;
  picker.dispatchEvent(new Event("change"));
};

describe("Delete template", () => {
  it("with nothing saved, says there is nothing to delete", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    $("template-delete").click();
    expect(note()).toBe("You have not saved any templates, so there is nothing to delete.");
    expect($("host-note").className).toContain("status-err");
  });
  it("with templates saved but none selected, says to pick one", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await save("Revenue");
    $<HTMLSelectElement>("template-list").value = "";
    $("template-delete").click();
    expect(note()).toBe("Pick one of your saved templates first, then press Delete.");
    expect(saved(), "nothing was deleted").toEqual(["Revenue"]);
  });
  it("on a starter, says starters stay", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const starter =
      $<HTMLSelectElement>("template-list").querySelector<HTMLOptionElement>("option[value^='builtin:']")!;
    $<HTMLSelectElement>("template-list").value = starter.value;
    $("template-delete").click();
    expect(note()).toBe(
      `“${starter.value.slice("builtin:".length)}” is a starter and can't be deleted — only templates you saved yourself can.`,
    );
  });
  it("after a real delete, says which template went, and keeps the others", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await save("Revenue");
    await save("Margin");
    pick("user:Revenue");
    $("template-delete").click();
    // The note now also offers Undo (nit 8); which template went, and that the others stay, is what this asserts.
    expect(note()).toBe("Deleted template “Revenue”. Undo delete brings it back until your next action.");
    expect(saved()).toEqual(["Margin"]);
  });
  it("control: a refused write still says what it said before, and deletes nothing", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await save("Revenue");
    pick("user:Revenue");
    const real = Storage.prototype.setItem;
    Storage.prototype.setItem = () => {
      throw new Error("full");
    };
    try {
      $("template-delete").click();
    } finally {
      Storage.prototype.setItem = real;
    }
    expect(note()).toContain("Couldn't delete that template");
    expect(note()).not.toContain("Deleted template");
    expect(saved()).toEqual(["Revenue"]);
  });
});
