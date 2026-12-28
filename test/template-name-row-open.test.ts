// @vitest-environment jsdom
import { afterAll, describe, expect, it } from "vitest";
import { $, bootPane, sleep } from "./helpers/pane-boot";
import { installHost, makeSlide } from "./helpers/office-host";

afterAll(async () => {
  await sleep(250);
});

describe("Save as template pressed while the name row is open", () => {
  it("leaves the typed name alone and saves once", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    $("template-save").click();
    const input = $<HTMLInputElement>("template-name");
    input.value = "Mine";
    $("template-save").click();
    expect(input.value).toBe("Mine");
    expect(document.activeElement).toBe(input);
    $("template-name-ok").click();
    await sleep(30);
    expect(Object.keys(JSON.parse(window.localStorage.getItem("ssf-charts-templates") ?? "{}"))).toEqual(["Mine"]);
    const note = $("host-note").textContent ?? "";
    expect(note).toContain("Saved template");
    expect(note).not.toContain("Replaced");
  });

  it("suggests a title of two lines as one name", async () => {
    const { state } = await import("../src/taskpane/pane-state");
    state.title = "Revenue\nby region";
    $("template-save").click();
    expect($<HTMLInputElement>("template-name").value).toBe("Revenue by region");
    $("template-name-cancel").click();
  });

  it("Escape closes the row from its buttons too", () => {
    $("template-save").click();
    $("template-name-ok").focus();
    $("template-name-ok").dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
    expect($("template-name-row").hidden).toBe(true);
  });

  it("an empty name is asked for again, not taken for a Cancel", async () => {
    $("template-save").click();
    $<HTMLInputElement>("template-name").value = "  ";
    $("template-name-ok").click();
    await sleep(30);
    expect($("template-name-row").hidden).toBe(false);
    expect($("host-note").textContent).toBe("A template needs a name.");
    $("template-name-cancel").click();
    expect($("host-note").textContent).toBe("");
  });
});

it("a long chart title is suggested only as far as a name may go", async () => {
  const { state } = await import("../src/taskpane/pane-state");
  state.title = "T".repeat(200);
  $("template-name-cancel").click();
  $("template-save").click();
  expect($<HTMLInputElement>("template-name").value).toHaveLength(60);
  $("template-name-cancel").click();
});
