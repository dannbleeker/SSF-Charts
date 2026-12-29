// @vitest-environment jsdom
import { expect, it } from "vitest";
import { sampleConfig } from "../src/core/samples";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, exportCfg, importConfig } from "./helpers/pane-boot";

const box = () => document.querySelector<HTMLSelectElement>('select[aria-label="Palette"]')!;
const names = () => [...box().options].map((o) => o.value);
const pick = (name: string) => {
  box().value = name;
  box().dispatchEvent(new Event("change", { bubbles: true }));
};
const OWN = ["#aa0000", "#00aa00", "#0000aa", "#777700"];

it("names a chart's own colours, and lets Default be picked over them", async () => {
  installHost([makeSlide("s1")]);
  await bootPane();
  expect(names()).not.toContain("Custom");
  await importConfig({ ...sampleConfig("stacked"), style: { palette: OWN } });
  expect(box().value).toBe("Custom");
  expect(exportCfg().style?.palette).toEqual(OWN);
  pick("Default");
  expect(exportCfg().style?.palette).toBeUndefined();
  expect(names()).not.toContain("Custom");
});

it("the exported style is what the pane draws with, a chart's own colours among it", async () => {
  installHost([makeSlide("s1")]);
  await bootPane();
  await importConfig({ ...sampleConfig("stacked"), style: { palette: OWN } });
  $("style-export").click();
  expect(JSON.parse($<HTMLTextAreaElement>("json-io").value).palette).toEqual(OWN);
});
