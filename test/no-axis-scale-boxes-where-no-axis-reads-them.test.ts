// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { sampleConfig } from "../src/core/samples";
import { $, bootPane, sleep } from "./helpers/pane-boot";

const boxes = () => document.querySelector('#options [data-number-key="scaleMin"]');

async function load(cfg: unknown) {
  ($("json-io") as HTMLTextAreaElement).value = JSON.stringify(cfg);
  $("json-import").click();
  await sleep(60);
}

describe("Axis scale boxes", () => {
  it("are not offered on a bump chart or a combo over 100% or Mekko columns, where nothing reads them", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await load(sampleConfig("line"));
    expect(boxes()).not.toBeNull();
    await load({ ...sampleConfig("line"), decorations: { bump: true } });
    expect(boxes()).toBeNull();
    for (const columns of ["stacked100", "mekko"]) {
      await load({ ...sampleConfig("combo"), combo: { columns } });
      expect(boxes()).toBeNull();
    }
    await load(sampleConfig("combo"));
    expect(boxes()).not.toBeNull();
  });
});
