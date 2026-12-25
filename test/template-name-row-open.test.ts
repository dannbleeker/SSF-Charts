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
});
