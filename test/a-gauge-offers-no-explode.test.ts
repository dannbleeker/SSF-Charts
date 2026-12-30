// @vitest-environment jsdom
import { expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { sampleConfig } from "../src/core/samples";
import { $, bootPane, optionLabel, sleep } from "./helpers/pane-boot";

const load = async (pie: { semi?: boolean }) => {
  ($("json-io") as HTMLTextAreaElement).value = JSON.stringify({ ...sampleConfig("doughnut"), pie });
  $("json-import").click();
  await sleep(50);
};

it("a semi-circle gauge has no slices to explode", async () => {
  installHost([makeSlide("s1")]);
  await bootPane();
  await load({ semi: true });
  expect(optionLabel("Explode slices")).toBeUndefined();
  await load({});
  expect(optionLabel("Explode slices")).toBeDefined();
});
