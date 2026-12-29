// @vitest-environment jsdom
/**
 * A chart too dense for the web went in as a picture and PowerPoint refused its settings: the note said the pane cannot re-open it,
 * then that it can still be edited in the pane (Insert), or that Explode turns it back (Insert batch). Both need the settings.
 */
import { afterEach, describe, expect, it, vi } from "vitest";
import { sampleConfig } from "../src/core/samples";
import { faults, installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, importConfig, sleep } from "./helpers/pane-boot";

const PNG = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mP8z8BQDwAEhQGAhKmMIQAAAABJRU5ErkJggg==";
vi.mock("../src/taskpane/chart-picture", async (orig) => ({
  ...(await orig<typeof import("../src/taskpane/chart-picture")>()),
  chartPicture: async () => ({
    png: "data:image/png;base64," + PNG,
    warn: "It went in as a picture.",
    editNote: "You can still edit it in this pane.",
  }),
}));
afterEach(() => {
  faults.refuseTagWrites = 0;
});

const config = () => ({ ...JSON.parse(JSON.stringify(sampleConfig("clustered"))), title: "t0" });
async function press(button: string, refuse: boolean, prep: () => Promise<void> | void) {
  const ctx = installHost([makeSlide("s1")]) as unknown as { presentation: { setSelectedSlides(ids: string[]): void } };
  ctx.presentation.setSelectedSlides(["s1"]);
  await bootPane();
  await prep();
  faults.refuseTagWrites = refuse ? 100000 : 0;
  $(button).click();
  await sleep(30);
  for (let i = 0; i < 600 && $<HTMLButtonElement>(button).disabled; i++) await sleep(10);
  return $("host-note").textContent ?? "";
}
const one = () => importConfig(config());
const list = () => {
  $<HTMLTextAreaElement>("json-io").value = JSON.stringify([config(), config()]);
};

describe("a rescue picture whose settings were refused", () => {
  it("Insert does not say it can be edited, and CONTROL: says so when the settings are on it", async () => {
    const refused = await press("insert", true, one);
    expect(refused).toContain("It went in as a picture.");
    expect(refused).not.toContain("You can still edit it");
    expect(await press("insert", false, one)).toContain("You can still edit it in this pane.");
  }, 60000);

  it("Insert batch does not offer Explode, and CONTROL: does when the settings are on them", async () => {
    const refused = await press("json-insert-batch", true, list);
    expect(refused).toMatch(/not editable from the pane/);
    expect(refused).not.toMatch(/Explode/);
    expect(await press("json-insert-batch", false, list)).toMatch(/Explode to native shapes/);
  }, 60000);
});
