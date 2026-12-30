// @vitest-environment jsdom
/** A row with several controls had one label round them all, so a click on the second one's words acted on the first. */
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";
import { CHART_KINDS, sampleConfig } from "../src/core/samples";

describe("a row of several controls", () => {
  it("gives the words beside each its own control", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const bad = new Set<string>();
    for (const { kind } of CHART_KINDS) {
      ($("json-io") as HTMLTextAreaElement).value = JSON.stringify(sampleConfig(kind));
      $("json-import").click();
      await sleep(40);
      for (const label of $("options").querySelectorAll("label")) {
        const controls = label.querySelectorAll("input, select");
        if (controls.length > 1) bad.add(label.textContent!.trim());
      }
    }
    expect([...bad]).toEqual([]);
  });
});
