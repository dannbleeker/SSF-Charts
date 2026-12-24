// @vitest-environment jsdom
import { afterAll, describe, expect, it } from "vitest";
import { $, bootPane, sleep } from "./helpers/pane-boot";
import { installHost, makeSlide } from "./helpers/office-host";

afterAll(async () => {
  await sleep(250);
});
const TKEY = "ssf-charts-templates";
describe("saving a template under a name already in use says it replaced one", () => {
  it("posts a note naming the template, and says nothing for a new name", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const save = async (name: string) => {
      $("template-save").click();
      $<HTMLInputElement>("template-name").value = name;
      $("template-name-ok").click();
      await sleep(20);
    };
    const setW = (v: string) => {
      const w = $<HTMLInputElement>("chart-w");
      w.value = v;
      w.dispatchEvent(new Event("input"));
    };
    setW("640");
    await save("Revenue");
    expect($("host-note").textContent, "a first save says it saved").toBe("Saved template “Revenue”.");
    setW("300");
    await save("Revenue");
    expect(JSON.parse(window.localStorage.getItem(TKEY) ?? "{}")["Revenue"].width).toBe(300);
    expect($("host-note").textContent).toBe("Replaced template “Revenue”.");
  });
});
