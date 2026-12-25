// @vitest-environment jsdom
import { afterAll, describe, expect, it } from "vitest";
import { $, bootPane, sleep } from "./helpers/pane-boot";
import { installHost, makeSlide } from "./helpers/office-host";

afterAll(async () => {
  await sleep(250);
});

describe("The process flow's highlight box", () => {
  it("says what it does, goes up to the last step, and keeps its value while the steps are typed anew", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    expect($("flow-highlight").closest("label")!.textContent).toContain("0 = none");
    const box = $<HTMLInputElement>("flow-highlight");
    const steps = $<HTMLInputElement>("flow-steps");
    const type = (text: string) => {
      steps.value = text;
      steps.dispatchEvent(new Event("input"));
    };
    expect([box.value, box.max]).toEqual(["2", "4"]);
    type("");
    type("Plan, Do, Check");
    expect([box.value, box.max]).toEqual(["2", "3"]);
  });
});
