// @vitest-environment jsdom
import { afterAll, describe, expect, it } from "vitest";
import { $, bootPane, sleep } from "./helpers/pane-boot";
import { installHost, makeSlide } from "./helpers/office-host";

afterAll(async () => {
  await sleep(250);
});

describe("The process flow's highlight box", () => {
  it("says what it does and cannot point past the last step", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    expect($("flow-highlight").closest("label")!.textContent).toContain("0 = none");
    const box = $<HTMLInputElement>("flow-highlight");
    box.value = "9";
    box.dispatchEvent(new Event("input"));
    expect(box.value).toBe("4");
    expect(box.max).toBe("4");
    box.value = "0";
    box.dispatchEvent(new Event("input"));
    expect(box.value).toBe("0");
  });
});
