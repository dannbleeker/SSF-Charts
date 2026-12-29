// @vitest-environment jsdom
import { afterAll, describe, expect, it } from "vitest";
import { $, bootPane, sleep } from "./helpers/pane-boot";
import { installHost, makeSlide } from "./helpers/office-host";

/**
 * Delete template removes it at once, and the note now offers Undo until the person's next action (nit 8). The button is
 * a real <button> next to the picker, so the keyboard reaches it; any other click, edit or pick takes the offer away.
 */
afterAll(async () => {
  await sleep(250);
});
const TKEY = "ssf-charts-templates";
const note = () => $("host-note").textContent ?? "";
const saved = () => Object.keys(JSON.parse(window.localStorage.getItem(TKEY) ?? "{}"));
const row = () => $("template-undo-row");
/** Whether the Undo offer is showing: false where the row does not exist (the control tests hold on the code that had none). */
const offered = () => document.getElementById("template-undo-row")?.hidden === false;
const save = async (name: string) => {
  $("template-save").click();
  $<HTMLInputElement>("template-name").value = name;
  $("template-name-ok").click();
  await sleep(20);
};
const pick = (value: string) => {
  const picker = $<HTMLSelectElement>("template-list");
  picker.value = value;
  picker.dispatchEvent(new Event("change", { bubbles: true }));
};
async function boot() {
  installHost([makeSlide("s1")]);
  await bootPane();
  await save("Revenue");
  await save("Margin");
  pick("user:Revenue");
  $("template-delete").click();
}

describe("Undo after Delete template", () => {
  it("a second press, as of a double click, leaves the offer and its note", async () => {
    await boot();
    const said = note();
    expect(said).toContain("Undo delete");
    $("template-delete").click();
    expect(note()).toBe(said);
    expect(offered()).toBe(true);
  });

  it("a keyboard undo ends the offer, as any other edit does", async () => {
    await boot();
    document.dispatchEvent(new KeyboardEvent("keydown", { key: "z", ctrlKey: true, bubbles: true }));
    expect(row().hidden).toBe(true);
  });

  it("a paste ends the offer: a pasted block fires no input event", async () => {
    await boot();
    $("template-delete").click();
    await sleep(10);
    expect($("template-undo-row").hidden).toBe(false);
    document.dispatchEvent(new Event("paste", { bubbles: true }));
    expect($("template-undo-row").hidden).toBe(true);
  });

  it("deletes at once, and offers a button and a note that says so", async () => {
    await boot();
    expect(saved()).toEqual(["Margin"]);
    expect(row().hidden).toBe(false);
    expect($("template-undo").tagName).toBe("BUTTON");
    expect($("template-undo").hasAttribute("tabindex"), "a tabindex would take it out of the keyboard's order").toBe(
      false,
    );
    expect(note()).toContain("Undo delete brings it back until your next action");
  });

  it("brings the template back, selected, with its chart, and takes the offer away", async () => {
    await boot();
    const before = JSON.parse(window.localStorage.getItem(TKEY)!);
    expect(before.Revenue).toBeUndefined();
    $("template-undo").click();
    expect(saved().sort()).toEqual(["Margin", "Revenue"]);
    expect(JSON.parse(window.localStorage.getItem(TKEY)!).Revenue, "the config was not the one deleted").toMatchObject({
      kind: expect.any(String),
    });
    expect($<HTMLSelectElement>("template-list").value).toBe("user:Revenue");
    expect(row().hidden).toBe(true);
    expect(note()).toBe("Restored template “Revenue”.");
  });

  it("leaves a template another pane saved under the name since as it is", async () => {
    await boot();
    const all = JSON.parse(window.localStorage.getItem(TKEY)!);
    window.localStorage.setItem(TKEY, JSON.stringify({ ...all, Revenue: { ...all.Margin, title: "Theirs" } }));
    $("template-undo").click();
    expect(JSON.parse(window.localStorage.getItem(TKEY)!).Revenue.title).toBe("Theirs");
    expect(row().hidden).toBe(true);
    expect(note()).toBe("A template named “Revenue” was saved after the delete, so it was left as it is.");
  });

  it("is a keyboard path: focus on the button leaves for the picker when the offer ends", async () => {
    await boot();
    $("template-undo").focus();
    expect(document.activeElement).toBe($("template-undo"));
    $("template-undo").click();
    expect(document.activeElement, "focus was left on a hidden button").not.toBe($("template-undo"));
    expect(document.activeElement).toBe($("template-list"));
  });

  it("goes away at the next action: a click elsewhere, a pick, an edit", async () => {
    for (const act of [
      () => $("template-save").click(),
      () => pick("user:Margin"),
      () => $("chart-title").dispatchEvent(new Event("input", { bubbles: true })),
    ]) {
      await boot();
      expect(row().hidden, "set-up: the offer is up").toBe(false);
      act();
      expect(row().hidden).toBe(true);
      expect(note(), "the note still names the button").not.toContain("Undo delete");
      await sleep(5);
      // A hidden offer cannot be taken: the template stays deleted.
      $("template-undo").click();
      expect(saved()).not.toContain("Revenue");
      $("template-name-cancel").click();
    }
  });

  it("CONTROL: a refused write deletes nothing and offers nothing", async () => {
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
    expect(offered(), "an offer is up after a refused delete").toBe(false);
    expect(saved()).toEqual(["Revenue"]);
  });

  it("CONTROL: a starter cannot be deleted and gets no Undo", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const starter =
      $<HTMLSelectElement>("template-list").querySelector<HTMLOptionElement>("option[value^='builtin:']")!;
    $<HTMLSelectElement>("template-list").value = starter.value;
    $("template-delete").click();
    expect(offered(), "an offer is up after a starter delete").toBe(false);
  });
});
